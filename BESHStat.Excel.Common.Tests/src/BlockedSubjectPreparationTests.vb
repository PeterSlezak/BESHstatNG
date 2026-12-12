Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlockedSubjectPreparationTests
    Public Shared Function Wide() As SpreadsheetRangeData
        Return Range(New Object(,) {{"V1", "V2", "V3"}, {1, 4, 3}, {2, 1, 6}, {9, Nothing, 8}, {4, 7, 5}, {6, 3, 9}}, 5, 2)
    End Function
    Public Shared Function Range(values As Object(,), Optional startRow As Integer = 0, Optional startColumn As Integer = 0) As SpreadsheetRangeData
        Dim input As New SpreadsheetRangeData With {.RowCount = values.GetLength(0), .ColumnCount = values.GetLength(1), .StartRow = startRow, .StartColumn = startColumn,
            .WorkbookId = If(startRow > 0, "book", ""), .WorksheetId = If(startRow > 0, "input-id", ""), .WorksheetName = If(startRow > 0, "Input", ""), .SelectionId = "capture", .SelectionRevision = "revision"}
        For r = 0 To values.GetLength(0) - 1
            Dim row As New List(Of SpreadsheetCellValue)
            For c = 0 To values.GetLength(1) - 1
                Dim value = values(r, c)
                row.Add(If(value Is Nothing, SpreadsheetCellValue.BlankCell(), If(TypeOf value Is String, SpreadsheetCellValue.TextCell(TryCast(value, String)), SpreadsheetCellValue.NumberCell(If(TypeOf value Is String OrElse value Is Nothing, 0, Convert.ToDouble(value, Globalization.CultureInfo.InvariantCulture))))))
            Next
            input.Rows.Add(row)
        Next
        Return input
    End Function
    Public Shared Function LongInput() As SpreadsheetRangeData
        Return Range(New Object(,) {{"Subject", "Visit", "Response"}, {"S2", "V3", 6}, {"S1", "V2", 4}, {"S4", "V1", 6}, {"S3", "V2", 7}, {"S2", "V1", 2}, {"S1", "V1", 1}, {"S3", "V3", 5}, {"S4", "V3", 9}, {"S2", "V2", 1}, {"S1", "V3", 3}, {"S4", "V2", 3}, {"S3", "V1", 4}}, 5, 2)
    End Function
    Public Shared Function Levels(ParamArray values As String()) As SpreadsheetCategoryValue()
        Return values.Select(Function(v) New SpreadsheetCategoryValue(SpreadsheetCellValue.TextCell(v))).ToArray()
    End Function
    Public Shared Function PrepareLong(Optional input As SpreadsheetRangeData = Nothing, Optional missing As BlockedSubjectMissingPolicy = BlockedSubjectMissingPolicy.Reject) As SpreadsheetTypedParseResult(Of BlockedSubjectPreparation)
        Return BlockedSubjectInputAdapter.PrepareLong(If(input, LongInput()), New SpreadsheetRepeatedParseOptions(), New BlockedSubjectOptions(missing), Levels("S1", "S2", "S3", "S4"), Levels("V1", "V2", "V3"))
    End Function
    Private Shared Function PreparedWide() As BlockedSubjectPreparation
        Dim result = BlockedSubjectInputAdapter.PrepareWide(Wide(), New SpreadsheetBlockParseOptions With {.Header = SpreadsheetHeaderMode.Required}, New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks))
        Assert.IsTrue(result.Success, String.Join(";", result.Validation.Issues.Select(Function(i) i.Message)))
        Return result.Data
    End Function
    Public Shared Sub EqualTables(expected As IEnumerable(Of ResultTable), actual As IEnumerable(Of ResultTable))
        Dim a = expected.ToArray(), b = actual.ToArray()
        Assert.AreEqual(a.Length, b.Length)
        For i = 0 To a.Length - 1
            Dim x = a(i).returnSelf(), y = b(i).returnSelf()
            Assert.AreEqual(x.GetLength(0), y.GetLength(0)) : Assert.AreEqual(x.GetLength(1), y.GetLength(1))
            For r = 0 To x.GetLength(0) - 1
                For c = 0 To x.GetLength(1) - 1
                    Assert.AreEqual(If(x(r, c) Is Nothing, Nothing, x(r, c).GetType()), If(y(r, c) Is Nothing, Nothing, y(r, c).GetType()))
                    If TypeOf x(r, c) Is Double Then
                        Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(x(r, c))), BitConverter.DoubleToInt64Bits(CDbl(y(r, c))))
                    Else
                        Assert.AreEqual(x(r, c), y(r, c))
                    End If
                Next
            Next
            CollectionAssert.AreEqual(a(i).PvalColumns.ToArray(), b(i).PvalColumns.ToArray())
            CollectionAssert.AreEqual(a(i).PvalCells.Select(Function(p) p.BodyRow.ToString() & ":" & p.BodyColumn.ToString()).ToArray(), b(i).PvalCells.Select(Function(p) p.BodyRow.ToString() & ":" & p.BodyColumn.ToString()).ToArray())
        Next
    End Sub
    <TestMethod>
    Public Sub WideSkipRemovesWholeBlockAndRetainsPhysicalGap()
        Dim input = PreparedWide(), matrix = input.CompleteMatrix()
        CollectionAssert.AreEqual(New Double() {1,4,3,2,1,6,4,7,5,6,3,9}, matrix.Cast(Of Double)().ToArray())
        CollectionAssert.AreEqual(New Integer() {0,1,3,4}, input.IncludedSubjects.ToArray())
        CollectionAssert.AreEqual(New Integer() {2}, input.ExcludedSubjects.ToArray())
        CollectionAssert.AreEqual(New Integer() {6,7,9,10}, input.IncludedSubjects.Select(Function(r) input.Cell(r,0).Response.WorksheetRow).ToArray())
        CollectionAssert.AreEqual(New Integer() {2,3,4}, Enumerable.Range(0,3).Select(Function(c) input.Cell(0,c).Response.WorksheetColumn).ToArray())
        Assert.AreEqual(BlockedResponsePresence.ObservedMissing, input.Cell(2,1).Presence)
        Assert.AreEqual("book", input.SourceFrame.WorkbookId)
        Assert.AreEqual(3.25, Enumerable.Range(0,4).Average(Function(r) matrix(r,0)))
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ExplicitNoncontiguousRowsAndUnknownColumnsRemainHonest(unknownColumns As Boolean)
        Dim source = Wide() : If unknownColumns Then source.StartColumn = 0
        Dim parsed = BlockedSubjectInputAdapter.PrepareWide(source, New SpreadsheetBlockParseOptions With {.Header = SpreadsheetHeaderMode.Required}, New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks), {5,6,7,12,16,19})
        Assert.IsTrue(parsed.Success)
        CollectionAssert.AreEqual(New Integer() {6,7,16,19}, parsed.Data.IncludedSubjects.Select(Function(r) parsed.Data.Cell(r,0).Response.WorksheetRow).ToArray())
        Assert.AreEqual(If(unknownColumns,0,2), parsed.Data.Cell(0,0).Response.WorksheetColumn)
    End Sub
    <TestMethod>
    Public Sub ShuffledLongUsesExplicitAxesAndActualPerCellRows()
        Dim result = PrepareLong() : Assert.IsTrue(result.Success)
        Dim input = result.Data
        CollectionAssert.AreEqual(PreparedWide().CompleteMatrix().Cast(Of Double)().ToArray(), input.CompleteMatrix().Cast(Of Double)().ToArray())
        Dim expected = New Integer(,) {{11,7,15},{10,14,6},{17,9,12},{8,16,13}}
        For r = 0 To 3
            For c = 0 To 2
                Assert.AreEqual(expected(r,c), input.Cell(r,c).Response.WorksheetRow)
                Assert.AreEqual(4, input.Cell(r,c).Response.WorksheetColumn)
                Assert.AreEqual(expected(r,c), input.Cell(r,c).SubjectSource.WorksheetRow)
            Next
        Next
        Console.WriteLine("BLOCKED_CAPTURE|" & String.Join(";", input.Cells.Select(Function(c) String.Join(",", c.SubjectIndex, c.TreatmentIndex, c.ObservationOrdinal, c.Response.WorksheetRow, c.Response.WorksheetColumn, BitConverter.DoubleToInt64Bits(c.Response.Value)))))
    End Sub
    <TestMethod>
    Public Sub FirstEncounterOrderIsIndependentOfDisplaySorting()
        Dim result = BlockedSubjectInputAdapter.PrepareLong(LongInput(), New SpreadsheetRepeatedParseOptions(), New BlockedSubjectOptions())
        CollectionAssert.AreEqual(New String() {"S2","S1","S4","S3"}, result.Data.Subjects.Select(Function(s) s.DisplayText).ToArray())
        CollectionAssert.AreEqual(New String() {"V3","V2","V1"}, result.Data.TreatmentNames.ToArray())
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)>
    Public Sub StructuralHoleAndObservedBlankHaveDistinctPolicies(policy As Integer)
        Dim raw = LongInput() : raw.Rows.RemoveAt(9) : raw.RowCount -= 1 : raw.Rows(7)(2) = SpreadsheetCellValue.BlankCell()
        Dim result = PrepareLong(raw, CType(policy, BlockedSubjectMissingPolicy))
        If policy = 0 Then
            Assert.IsFalse(result.Success) : Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code="blocked.incomplete")) : Return
        End If
        Assert.IsTrue(result.Success)
        Dim p = result.Data
        Assert.AreEqual(BlockedResponsePresence.AbsentCombination, p.Cell(1,1).Presence)
        Assert.IsNull(p.Cell(1,1).ResponseSource)
        Assert.AreEqual(BlockedResponsePresence.ObservedMissing, p.Cell(2,2).Presence)
        Assert.AreEqual(12, p.Cell(2,2).ResponseSource.WorksheetRow)
        Assert.AreEqual(10,p.Cells.Where(Function(c) c.Presence=BlockedResponsePresence.Present).Count())
        If policy = 1 Then
            CollectionAssert.AreEqual(New Integer() {0,3}, p.IncludedSubjects.ToArray())
            CollectionAssert.AreEqual(New Double() {1,4,3,6,3,9}, p.CompleteMatrix().Cast(Of Double)().ToArray())
        Else
            Assert.AreEqual(4,p.IncludedSubjects.Count)
            Assert.ThrowsException(Of InvalidOperationException)(Sub() p.CompleteMatrix())
        End If
    End Sub
    <DataTestMethod> <DataRow("conflict")> <DataRow("exact")> <DataRow("blank")>
    Public Sub DuplicateSubjectVisitAlwaysRejectsBeforeResponseExclusion(kind As String)
        Dim raw = LongInput(), row = New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.TextCell("S1"),SpreadsheetCellValue.TextCell("V1"),If(kind="blank",SpreadsheetCellValue.BlankCell(),SpreadsheetCellValue.NumberCell(If(kind="exact",1,999)))}
        raw.Rows.Add(row) : raw.RowCount += 1
        Dim result = PrepareLong(raw, BlockedSubjectMissingPolicy.SkipIncompleteBlocks)
        Assert.IsFalse(result.Success) : StringAssert.Contains(result.Validation.Issues.Last().Message,"Duplicate")
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub ExplicitAxisCoverageRejectsMissingExtraDuplicateAndWrongTypedLevel(which As Integer)
        Dim order = Levels("S1","S2","S3","S4").ToList()
        Select Case which
            Case 0 : order.RemoveAt(3)
            Case 1 : order.Add(Levels("S5")(0))
            Case 2 : order(3)=order(0)
            Case 3 : order(0)=New SpreadsheetCategoryValue(SpreadsheetCellValue.NumberCell(1))
        End Select
        Assert.IsFalse(BlockedSubjectInputAdapter.PrepareLong(LongInput(),New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(),order).Success)
    End Sub
    <TestMethod>
    Public Sub TypedCategoryIdentityAndEncounterOrderRemainExact()
        Dim raw = Range(New Object(,) {{"s","v","y"},{"1","V:|",1},{1,"V:|",2},{" Žluťoučký ","V:|",3},{"a","V:|",4},{"A","V:|",5}},5,1)
        Dim p=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(minimumTreatments:=1)).Data
        Assert.AreEqual(5,p.Subjects.Count)
        Assert.AreNotEqual(p.Subjects(0).Key,p.Subjects(1).Key)
        Assert.AreEqual(" Žluťoučký ",p.Subjects(2).DisplayText)
        Assert.AreNotEqual(p.Subjects(3).Key,p.Subjects(4).Key)
        Assert.AreEqual("V:|",p.TreatmentNames(0))
    End Sub
    <DataTestMethod> <DataRow("roles")> <DataRow("header")> <DataRow("nonfinite")> <DataRow("error")> <DataRow("numeric-text")> <DataRow("orphan")> <DataRow("missing-group")> <DataRow("changed-group")> <DataRow("invalid-policy")> <DataRow("duplicate-option")>
    Public Sub InvalidExplicitRolesValuesAndGroupsDoNotPublish(kind As String)
        Dim raw=LongInput(), roles As New SpreadsheetRepeatedParseOptions()
        Select Case kind
            Case "roles" : roles.VisitColumnIndex=roles.SubjectColumnIndex
            Case "header" : roles.Header=SpreadsheetHeaderMode.Auto
            Case "nonfinite" : raw.Rows(1)(2)=SpreadsheetCellValue.NumberCell(Double.NaN)
            Case "error" : raw.Rows(1)(2)=SpreadsheetCellValue.ErrorCell("#N/A") : roles.CellPolicy.Errors=SpreadsheetErrorPolicy.TreatAsMissing
            Case "numeric-text" : raw.Rows(1)(2)=SpreadsheetCellValue.TextCell("6")
            Case "orphan" : raw.Rows(1)(0)=SpreadsheetCellValue.BlankCell()
            Case "missing-group","changed-group"
                For Each row In raw.Rows : row.Add(SpreadsheetCellValue.TextCell("G")) : Next
                raw.ColumnCount+=1 : roles.GroupColumnIndex=3
                raw.Rows(5)(3)=If(kind="missing-group",SpreadsheetCellValue.BlankCell(),SpreadsheetCellValue.TextCell("H"))
            Case "invalid-policy" : roles.Missing=CType(999,SpreadsheetIncompleteObservationPolicy)
            Case "duplicate-option" : roles.RejectDuplicateSubjectVisits=False
        End Select
        Dim p=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions(BlockedSubjectMissingPolicy.PreserveIncomplete))
        Assert.IsFalse(p.Success) : Assert.IsNull(p.Data) : Assert.IsTrue(p.Validation.HasErrors)
    End Sub
    <TestMethod>
    Public Sub CapturedValuesOptionsAndAxesCannotBeMutatedByCaller()
        Dim raw=LongInput(), order=Levels("S1","S2","S3","S4"), roles As New SpreadsheetRepeatedParseOptions()
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions(),order,Levels("V1","V2","V3"))
        raw.Rows(6)(2).NumberValue=999 : order(0)=Levels("changed")(0) : roles.ResponseColumnIndex=0
        Assert.AreEqual(1.0,result.Data.Cell(0,0).Response.Value)
        Assert.AreEqual("S1",result.Data.Subjects(0).DisplayText)
        Dim matrix=result.Data.CompleteMatrix() : matrix(0,0)=999
        Assert.AreEqual(1.0,result.Data.CompleteMatrix()(0,0))
    End Sub
    <TestMethod>
    Public Sub SignedZeroEvidenceMismatchRejectsAndDirectArraysHaveUnknownPhysicalIdentity()
        Dim negative=BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim matrix=New Double(,) {{negative,1},{0,1}}, names=New String() {"same","same"}
        Dim p=BlockedSubjectInputAdapter.FromComplete(matrix,names)
        Assert.AreEqual(Long.MinValue,BitConverter.DoubleToInt64Bits(p.Cell(0,0).Response.Value))
        Assert.AreEqual(0,p.Cell(0,0).Response.WorksheetRow) : Assert.IsNull(p.SourceFrame) : Assert.IsNull(p.Subjects(0))
        Dim evidence As New SpreadsheetNumericBlocks(names,{New SpreadsheetNumericObservation() {New SpreadsheetNumericObservation(0,1,1,0,0),New SpreadsheetNumericObservation(1,1,2,0,0)},New SpreadsheetNumericObservation() {New SpreadsheetNumericObservation(0,2,1,0,0),New SpreadsheetNumericObservation(1,2,2,0,0)}})
        Assert.ThrowsException(Of ArgumentException)(Sub() BlockedSubjectInputAdapter.FromComplete(matrix,names,evidence))
        Assert.ThrowsException(Of ArgumentException)(Sub() BlockedSubjectInputAdapter.FromComplete(matrix,{"changed","same"},New SpreadsheetNumericBlocks(names,evidence.Blocks)))
    End Sub
    <DataTestMethod> <DataRow(99,True)> <DataRow(100,True)> <DataRow(101,False)>
    Public Sub SparseCrossProductIsBoundedWithoutLosingObservations(n As Integer, available As Boolean)
        Dim raw=Range(New Object(,) {{"s","v","y"}},1,1)
        For i=0 To n-1
            raw.Rows.Add(New List(Of SpreadsheetCellValue) From {SpreadsheetCellValue.NumberCell(i),SpreadsheetCellValue.NumberCell(i Mod 100),SpreadsheetCellValue.NumberCell(i)})
        Next
        raw.RowCount=raw.Rows.Count
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(BlockedSubjectMissingPolicy.PreserveIncomplete))
        Assert.IsTrue(result.Success) : Assert.AreEqual(n,result.Data.Cells.Count)
        Assert.AreEqual(available,result.Data.DenseProjectionAvailable)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() result.Data.CompleteMatrix())
        Assert.AreEqual(Not available,result.Validation.Issues.Any(Function(i) i.Code="blocked.dense-unavailable"))
    End Sub
    <TestMethod>
    Public Sub BinaryProjectionDoesNotChangeGeneralNumericAdmission()
        Dim p=BlockedSubjectInputAdapter.FromComplete(New Double(,) {{0,1},{1,0}},{"A","B"})
        Assert.AreEqual(0.0,p.CompleteMatrix(True)(0,0))
        Dim other=BlockedSubjectInputAdapter.FromComplete(New Double(,) {{2,1}},{"A","B"})
        Assert.AreEqual(2.0,other.CompleteMatrix()(0,0))
        Assert.ThrowsException(Of ArgumentException)(Sub() other.CompleteMatrix(True))
    End Sub
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)>
    Public Sub CancelledPreparationAndReportCannotPublish(which As Integer)
        Dim token=New CancellationToken(True)
        Select Case which
            Case 0 : Assert.ThrowsException(Of OperationCanceledException)(Sub() BlockedSubjectInputAdapter.PrepareWide(Wide(),New SpreadsheetBlockParseOptions(),New BlockedSubjectOptions(),cancellation:=token))
            Case 1 : Assert.ThrowsException(Of OperationCanceledException)(Sub() BlockedSubjectInputAdapter.PrepareLong(LongInput(),New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(),cancellation:=token))
            Case 2 : Assert.ThrowsException(Of OperationCanceledException)(Sub() BlockedSubjectReportPolicy.Repeated(PreparedWide(),New RepeatedAnovaWorkflowOptions(),token))
            Case 3 : Assert.ThrowsException(Of OperationCanceledException)(Sub() BlockedSubjectReportPolicy.Friedman(PreparedWide(),0.05,cancellation:=token))
        End Select
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ExistingReportOwnersConsumeSameMappedValuesAndEveryTableCell(allOptions As Boolean)
        Dim wide=PreparedWide(), longitudinal=PrepareLong().Data
        Dim options As New RepeatedAnovaWorkflowOptions(0.05,allOptions,allOptions,allOptions,allOptions,allOptions,allOptions)
        Dim old=AnovaWorkflowPolicy.RunRepeated(wide.CompleteMatrix(),wide.TreatmentNames.ToArray(),options)
        old.ThrowIfFailed()
        For Each p In New BlockedSubjectPreparation() {wide,longitudinal}
            Dim actual=BlockedSubjectReportPolicy.Repeated(p,options)
            Assert.AreSame(p,actual.Input) : Assert.AreSame(options,actual.Options)
            EqualTables(old.ToLegacyTables(),actual.Report.ToLegacyTables())
            Assert.AreEqual(1,actual.Report.Calls.Where(Function(c) c="compute").Count())
            Dim plots As New FriedmanPlotOptions(allOptions,allOptions)
            Dim f=BlockedSubjectReportPolicy.Friedman(p,0.05,plots)
            Assert.AreSame(p,f.Input)
            EqualTables(FriedmanReportPolicy.Prepare(wide.CompleteMatrix(),wide.TreatmentNames.ToArray(),0.05,plots).Tables,f.Report.Tables)
            Console.WriteLine("BLOCKED_REPORT_CAPTURE|" & allOptions.ToString() & "|" & String.Join(";", actual.Report.ToLegacyTables().Select(Function(t) String.Join("~", t.returnSelf().Cast(Of Object)().Select(Function(v) If(TypeOf v Is Double, "D:" & BitConverter.DoubleToInt64Bits(CDbl(v)).ToString(), If(v Is Nothing, "null", v.GetType().Name & ":" & v.ToString())))))))
        Next
    End Sub
    <TestMethod>
    Public Sub OldWidePhysicalRowGuardStillRejectsLongRows()
        Dim p=PrepareLong().Data, blocks As New List(Of IEnumerable(Of SpreadsheetNumericObservation))
        For r=0 To 3
            Dim index=r : blocks.Add(Enumerable.Range(0,3).Select(Function(c) p.Cell(index,c).Response).ToArray())
        Next
        Dim old=AnovaWorkflowPolicy.RunRepeated(p.CompleteMatrix(),p.TreatmentNames.ToArray(),New RepeatedAnovaWorkflowOptions(),New SpreadsheetNumericBlocks(p.TreatmentNames,blocks))
        Assert.IsTrue(old.Validation.HasErrors)
        Assert.AreEqual(0,old.Calls.Count)
        Assert.IsTrue(old.Validation.Issues.Any(Function(i) i.Code="ANOVA_SOURCE_MAP"))
        Assert.IsNotNull(BlockedSubjectReportPolicy.Repeated(p,New RepeatedAnovaWorkflowOptions()).Report)
    End Sub
    <DataTestMethod> <DataRow("all-missing-subject")> <DataRow("all-missing-visit")> <DataRow("all-missing-grid")>
    Public Sub MissingResponsesRetainKnownAxesBeforeCompleteCaseExclusion(kind As String)
        Dim raw=LongInput()
        For Each row In raw.Rows.Skip(1)
            If kind="all-missing-grid" OrElse (kind="all-missing-subject" AndAlso row(0).TextValue="S1") OrElse (kind="all-missing-visit" AndAlso row(1).TextValue="V1") Then row(2)=SpreadsheetCellValue.BlankCell()
        Next
        Dim kept=PrepareLong(raw,BlockedSubjectMissingPolicy.PreserveIncomplete)
        Assert.IsTrue(kept.Success) : Assert.AreEqual(4,kept.Data.Subjects.Count) : Assert.AreEqual(3,kept.Data.Visits.Count)
        Assert.ThrowsException(Of InvalidOperationException)(Sub() kept.Data.CompleteMatrix())
        Dim skipped=PrepareLong(raw,BlockedSubjectMissingPolicy.SkipIncompleteBlocks)
        Assert.AreEqual(kind="all-missing-subject",skipped.Success)
        If skipped.Success Then CollectionAssert.AreEqual(New Integer() {1,2,3},skipped.Data.IncludedSubjects.ToArray())
    End Sub
    <DataTestMethod> <DataRow("ragged")> <DataRow("row-count")> <DataRow("negative-row")> <DataRow("duplicate-row")> <DataRow("row-id-count")> <DataRow("cell-policy")> <DataRow("names")> <DataRow("negative-column")> <DataRow("overflow-row")>
    Public Sub InvalidWideCaptureMetadataCannotProduceMatrix(kind As String)
        Dim raw=Wide(), ids As Integer()=Nothing, names As String()=Nothing
        Dim options As New SpreadsheetBlockParseOptions With {.Header=SpreadsheetHeaderMode.Required}
        Select Case kind
            Case "ragged" : raw.Rows(1).RemoveAt(0)
            Case "row-count" : raw.RowCount+=1
            Case "negative-row" : ids=New Integer() {5,6,7,-1,9,10}
            Case "duplicate-row" : ids=New Integer() {5,6,7,7,9,10}
            Case "row-id-count" : ids=New Integer() {5}
            Case "cell-policy" : options.CellPolicy.NumericText=CType(999,SpreadsheetNumericTextPolicy)
            Case "names" : names=New String() {"V1"}
            Case "negative-column" : raw.StartColumn=-1
            Case "overflow-row" : raw.StartRow=Integer.MaxValue
        End Select
        Dim result=BlockedSubjectInputAdapter.PrepareWide(raw,options,New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks),ids,names)
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
    End Sub
    <DataTestMethod> <DataRow(1,1,True)> <DataRow(1,2,False)> <DataRow(2,2,True)> <DataRow(3,2,False)>
    Public Sub CallerSpecificTreatmentMinimumIsAppliedAfterWholeBlockPolicy(treatments As Integer, minimum As Integer, valid As Boolean)
        Dim raw=Range(New Object(,) {{1,2,3}})
        raw.Rows(0)=raw.Rows(0).Take(treatments).ToList() : raw.ColumnCount=treatments
        If treatments=3 Then raw.Rows(0)(0)=SpreadsheetCellValue.BlankCell()
        Dim result=BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions(),New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks,minimumTreatments:=minimum))
        Assert.AreEqual(valid,result.Success)
    End Sub
    <TestMethod>
    Public Sub HeaderSourceAndDuplicateWideLabelsRetainSelectionIdentity()
        Dim raw=Wide() : raw.Rows(0)(0)=SpreadsheetCellValue.TextCell(" same ") : raw.Rows(0)(1)=SpreadsheetCellValue.TextCell(" same ")
        Dim p=BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions With {.Header=SpreadsheetHeaderMode.Required},New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks)).Data
        Assert.AreEqual(" same ",p.TreatmentNames(0)) : Assert.AreEqual(" same ",p.TreatmentNames(1))
        Assert.AreEqual(5,p.SourceHeaders(0).WorksheetRow) : Assert.AreEqual(2,p.SourceHeaders(0).WorksheetColumn)
        raw.Rows(0)(0).TextValue="changed" : Assert.AreEqual(" same ",p.SourceHeaders(0).TextValue)
        Dim strict=BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions With {.Header=SpreadsheetHeaderMode.Required,.RequireUniqueNames=True},New BlockedSubjectOptions(BlockedSubjectMissingPolicy.SkipIncompleteBlocks))
        Assert.IsTrue(strict.Success)
    End Sub
    <TestMethod>
    Public Sub ExplicitBooleanPolicyPreservesBinaryZeroAndRejectsDefaultCoercion()
        Dim raw=Range(New Object(,) {{1,1},{1,1}}) : raw.Rows(0)(0)=SpreadsheetCellValue.BooleanCell(False)
        Assert.IsFalse(BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions(),New BlockedSubjectOptions()).Success)
        Dim parsed=BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions With {.CellPolicy=New SpreadsheetCellPolicyOptions With {.AllowBooleanNumbers=True}},New BlockedSubjectOptions())
        Assert.IsTrue(parsed.Success) : Assert.AreEqual(0.0,parsed.Data.CompleteMatrix(True)(0,0))
        Assert.AreEqual(BlockedResponsePresence.Present,parsed.Data.Cell(0,0).Presence)
    End Sub
    <TestMethod>
    Public Sub UnknownPolicyAndMalformedAxisCannotEnterConsumer()
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim invalid = New BlockedSubjectOptions(CType(999,BlockedSubjectMissingPolicy))
        End Sub)
        Assert.ThrowsException(Of ArgumentException)(Sub()
            Dim invalid = New BlockedSubjectOptions(minimumBlocks:=0)
        End Sub)
        Dim p=PrepareLong().Data
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() p.Cell(4,0))
        Assert.ThrowsException(Of ArgumentException)(Sub() BlockedSubjectReportPolicy.Friedman(p,Double.NaN))
        Assert.ThrowsException(Of ArgumentException)(Sub() BlockedSubjectReportPolicy.Repeated(PrepareLong(LongInput(),BlockedSubjectMissingPolicy.PreserveIncomplete).Data,New RepeatedAnovaWorkflowOptions(Double.NaN)))
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub MixedModelAssignmentsCannotBeSilentlyDiscardedByBlockedAdmission(random As Boolean)
        Dim roles As New SpreadsheetMixedModelParseOptions()
        If random Then
            roles.RandomGroupColumnIndices=New Integer() {0}
        Else
            roles.FixedEffectColumnIndices=New Integer() {0}
        End If
        Dim result=BlockedSubjectInputAdapter.PrepareLong(LongInput(),roles,New BlockedSubjectOptions())
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Assert.IsTrue(result.Validation.Issues.Any(Function(i) i.Code="blocked.invalid" AndAlso i.Message.Contains("fixed/random")))
        roles.FixedEffectColumnIndices=New Integer() {} : roles.RandomGroupColumnIndices=New Integer() {}
        Assert.IsTrue(BlockedSubjectInputAdapter.PrepareLong(LongInput(),roles,New BlockedSubjectOptions()).Success)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub TimeOrderingErrorsRetainActualRowAndNonadjacentColumnMapping(mapped As Boolean)
        Dim raw=Range(New Object(,) {{"Subject","Visit","Response"},{"S1",2,10},{"S1",1,11}},5,2)
        Dim rows As Integer()=If(mapped,New Integer() {5,10,20},Nothing)
        Dim columns As SpreadsheetFrameColumn()=If(mapped,New SpreadsheetFrameColumn() {
            New SpreadsheetFrameColumn("Subject",1,2),New SpreadsheetFrameColumn("Visit",3,6),New SpreadsheetFrameColumn("Response",5,9)},Nothing)
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions With {.RequireAscendingVisits=True},
            New BlockedSubjectOptions(),rowIds:=rows,columnMap:=columns)
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Dim issue=result.Validation.Issues.Single(Function(i) i.Code="repeat.visit-order")
        Assert.AreEqual(3,issue.SelectedRow) : Assert.AreEqual(If(mapped,3,2),issue.SelectedColumn)
        Assert.AreEqual(If(mapped,20,7),issue.WorksheetRow) : Assert.AreEqual(If(mapped,6,3),issue.WorksheetColumn)
    End Sub

    Private Shared Function GapColumns(Optional group As Boolean = False) As SpreadsheetFrameColumn()
        Dim columns As New List(Of SpreadsheetFrameColumn) From {
            New SpreadsheetFrameColumn("Subject",1,2), New SpreadsheetFrameColumn("Visit",3,6), New SpreadsheetFrameColumn("Response",5,9)}
        If group Then columns.Add(New SpreadsheetFrameColumn("Group",7,12))
        Return columns.ToArray()
    End Function
    Private Shared Sub Coordinates(issue As SpreadsheetValidationIssue, sr As Integer, sc As Integer, wr As Integer, wc As Integer)
        Assert.AreEqual(sr,issue.SelectedRow) : Assert.AreEqual(sc,issue.SelectedColumn)
        Assert.AreEqual(wr,issue.WorksheetRow) : Assert.AreEqual(wc,issue.WorksheetColumn)
    End Sub
    <DataTestMethod> <DataRow(0,False)> <DataRow(1,False)> <DataRow(2,False)> <DataRow(3,False)>
    <DataRow(0,True)> <DataRow(1,True)> <DataRow(2,True)> <DataRow(3,True)>
    Public Sub EarlyNonfiniteDiagnosticsUseValidatedCaptureAxes(mapping As Integer, noHeader As Boolean)
        For Each bad In New Double() {Double.NaN,Double.PositiveInfinity,Double.NegativeInfinity}
            Dim raw=If(noHeader,Range(New Object(,) {{"S1",1,10},{"S1",2,bad}},5,2),Range(New Object(,) {{"Subject","Visit","Response"},{"S1",1,10},{"S1",2,bad}},5,2))
            Dim roles As New SpreadsheetRepeatedParseOptions With {.Header=If(noHeader,SpreadsheetHeaderMode.None,SpreadsheetHeaderMode.Required)}
            Dim baseline=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions())
            Dim rows As Integer()=If((mapping And 1)>0,If(noHeader,New Integer() {10,20},New Integer() {5,10,20}),Nothing)
            Dim columns=If((mapping And 2)>0,GapColumns(),Nothing)
            Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions(),rowIds:=rows,columnMap:=columns)
            Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
            Dim original=baseline.Validation.Issues.Single(Function(i) i.Code="cell.invalid-value")
            Dim issue=result.Validation.Issues.Single(Function(i) i.Code="cell.invalid-value")
            Assert.AreEqual(original.Code,issue.Code) : Assert.AreEqual(original.Severity,issue.Severity)
            Assert.AreEqual(original.Message,issue.Message) : Assert.AreEqual(original.FieldPath,issue.FieldPath)
            Coordinates(issue,If(noHeader,2,3),If(columns Is Nothing,3,5),If(rows Is Nothing,If(noHeader,6,7),20),If(columns Is Nothing,4,9))
        Next
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub WideEarlyParserFailuresMapRowsWithoutDoubleMapping(preserve As Boolean)
        Dim raw=Wide() : raw.Rows(2)(2)=SpreadsheetCellValue.NumberCell(Double.NaN)
        Dim result=BlockedSubjectInputAdapter.PrepareWide(raw,New SpreadsheetBlockParseOptions With {.Header=SpreadsheetHeaderMode.Required},
            New BlockedSubjectOptions(If(preserve,BlockedSubjectMissingPolicy.PreserveIncomplete,BlockedSubjectMissingPolicy.SkipIncompleteBlocks)),{5,10,20,30,40,50})
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Coordinates(result.Validation.Issues.Single(Function(i) i.Code="cell.invalid-value"),3,3,20,4)
    End Sub
    <TestMethod>
    Public Sub HeaderFailureAndUnknownPhysicalColumnKeepActualCaptureIdentity()
        Dim raw=Range(New Object(,) {{"Subject",Nothing,"Response"},{"S1",1,10},{"S1",2,11}},5,2)
        Dim columns=GapColumns() : columns(1)=New SpreadsheetFrameColumn("Visit",3,0)
        Dim plain=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions())
        Dim mapped=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(),rowIds:={8,10,20},columnMap:=columns)
        Assert.IsFalse(mapped.Success) : Assert.IsNull(mapped.Data)
        Dim original=plain.Validation.Issues.Single(Function(i) i.SelectedRow=1 AndAlso i.SelectedColumn=2)
        Dim issue=mapped.Validation.Issues.Single(Function(i) i.Code=original.Code)
        Coordinates(issue,1,3,8,0) : Assert.AreEqual(original.Message,issue.Message) : Assert.AreEqual(original.FieldPath,issue.FieldPath)
    End Sub
    <DataTestMethod> <DataRow("short-row")> <DataRow("long-row")> <DataRow("duplicate-row")> <DataRow("zero-row")> <DataRow("negative-row")>
    <DataRow("short-column")> <DataRow("long-column")> <DataRow("null-column")> <DataRow("duplicate-selected")> <DataRow("duplicate-physical")>
    Public Sub InvalidCaptureMapCannotMaskEarlyParserFailure(kind As String)
        Dim raw=Range(New Object(,) {{"Subject","Visit","Response"},{"S1",1,10},{"S1",2,Double.NaN}},5,2)
        Dim rows As Integer()={5,10,20}, columns=GapColumns()
        Select Case kind
            Case "short-row" : rows={5,10}
            Case "long-row" : rows={5,10,20,30}
            Case "duplicate-row" : rows={5,10,10}
            Case "zero-row" : rows={5,10,0}
            Case "negative-row" : rows={5,10,-1}
            Case "short-column" : columns=columns.Take(2).ToArray()
            Case "long-column" : columns=GapColumns(True)
            Case "null-column" : columns(1)=Nothing
            Case "duplicate-selected" : columns(1)=New SpreadsheetFrameColumn("Visit",1,6)
            Case "duplicate-physical" : columns(1)=New SpreadsheetFrameColumn("Visit",3,2)
        End Select
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(),rowIds:=rows,columnMap:=columns)
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Dim rowInvalid=kind.EndsWith("row",StringComparison.Ordinal)
        Dim mapIssue=result.Validation.Issues.Single(Function(i) i.Code=If(rowInvalid,"blocked.row-map","blocked.column-map"))
        Coordinates(mapIssue,0,0,0,0)
        Coordinates(result.Validation.Issues.Single(Function(i) i.Code="cell.invalid-value"),3,If(rowInvalid,5,0),If(rowInvalid,0,20),If(rowInvalid,9,0))
    End Sub
    <DataTestMethod> <DataRow("null")> <DataRow("ragged")> <DataRow("dimensions")> <DataRow("overflow")>
    Public Sub MalformedCaptureHasNoInventedSourceLocation(kind As String)
        Dim raw=LongInput()
        Select Case kind
            Case "null" : raw=Nothing
            Case "ragged" : raw.Rows(1).RemoveAt(2)
            Case "dimensions" : raw.RowCount+=1
            Case "overflow" : raw.StartRow=Integer.MaxValue
        End Select
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,New SpreadsheetRepeatedParseOptions(),New BlockedSubjectOptions(),rowIds:={5,10,20},columnMap:=GapColumns())
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Assert.IsTrue(result.Validation.Issues.Count>0)
        For Each issue In result.Validation.Issues
            If issue.SelectedRow=0 AndAlso issue.SelectedColumn=0 Then Coordinates(issue,0,0,0,0)
        Next
    End Sub
    <DataTestMethod> <DataRow("time")> <DataRow("calendar")> <DataRow("group")> <DataRow("response")> <DataRow("duplicate")>
    Public Sub OptionalGroupDoesNotStealVisitOrResponseDiagnostics(kind As String)
        Dim raw=Range(New Object(,) {{"Subject","Visit","Response","Group"},{"S1",1,10,"G"},{"S1",2,11,"G"}},5,2)
        Dim roles As New SpreadsheetRepeatedParseOptions With {.GroupColumnIndex=3}
        Dim sr=2, sc=3, wr=10, wc=6, code="blocked.observation"
        Select Case kind
            Case "time" : roles.RequireAscendingVisits=True : raw.Rows(1)(1)=SpreadsheetCellValue.TextCell("late")
            Case "calendar" : roles.InterpretVisitAsDate=True
            Case "group" : raw.Rows(1)(3)=SpreadsheetCellValue.BlankCell() : sc=7 : wc=12
            Case "response" : raw.Rows(1)(2)=SpreadsheetCellValue.TextCell("invalid") : sc=5 : wc=9
            Case "duplicate" : raw.Rows(2)(1)=SpreadsheetCellValue.NumberCell(1) : sr=3 : wr=20 : code="blocked.observation"
        End Select
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions(),rowIds:={5,10,20},columnMap:=GapColumns(True))
        Assert.IsFalse(result.Success) : Assert.IsNull(result.Data)
        Coordinates(result.Validation.Issues.First(Function(i) i.Code=code),sr,sc,wr,wc)
    End Sub
    Private Shared Function CompleteEvidence(matrix As Double(,), selected As Integer(,), physical As Integer(,), Optional names As String()=Nothing) As SpreadsheetNumericBlocks
        Dim blocks As New List(Of IEnumerable(Of SpreadsheetNumericObservation))
        For r = 0 To matrix.GetLength(0) - 1
            Dim rr As Integer = r
            blocks.Add(Enumerable.Range(0, matrix.GetLength(1)).Select(Function(c) New SpreadsheetNumericObservation(matrix(rr, c), rr + 2, selected(rr, c), 6 + rr * 3, physical(rr, c))).ToArray())
        Next
        Return New SpreadsheetNumericBlocks(If(names,New String() {"A","B"}),blocks)
    End Function
    <DataTestMethod> <DataRow("physical")> <DataRow("selected")> <DataRow("both")> <DataRow("drift")> <DataRow("cross-unknown")> <DataRow("known-drift")>
    Public Sub EqualValuesCannotConcealCrossBlockTreatmentColumnConflict(kind As String)
        Dim matrix As Double(,)={{1,1},{2,2}}, selected As Integer(,)={{1,2},{1,2}}, physical As Integer(,)={{2,3},{2,3}}
        Select Case kind
            Case "physical" : physical(1,0)=3 : physical(1,1)=2
            Case "selected" : selected(1,0)=2 : selected(1,1)=1
            Case "both" : physical(1,0)=3 : physical(1,1)=2 : selected(1,0)=2 : selected(1,1)=1
            Case "drift" : physical(1,0)=9
            Case "cross-unknown" : physical(0,1)=0 : physical(1,0)=0 : physical(1,1)=2
            Case "known-drift" : physical(0,1)=0 : physical(1,0)=9
        End Select
        Dim evidence=CompleteEvidence(matrix,selected,physical), entries=0
        For Each consumer In New String() {"Repeated","Friedman"}
            Assert.ThrowsException(Of ArgumentException)(Sub()
                Dim input=BlockedSubjectInputAdapter.FromComplete(matrix,{"A","B"},evidence)
                entries+=1
                If consumer="Repeated" Then
                    BlockedSubjectReportPolicy.Repeated(input,New RepeatedAnovaWorkflowOptions())
                Else
                    BlockedSubjectReportPolicy.Friedman(input,.05)
                End If
            End Sub)
        Next
        Assert.AreEqual(0,entries,"Invalid evidence reached a report owner.")
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub PartialUnknownNonadjacentColumnsRemainUnimputedAndReportable(equalValues As Boolean)
        Dim matrix As Double(,)=If(equalValues,New Double(,) {{1,1},{2,2}},New Double(,) {{1,4},{2,1}})
        Dim names As String()={"same","same"}, selected As Integer(,)={{1,5},{1,5}}, physical As Integer(,)={{0,9},{2,0}}
        Dim input=BlockedSubjectInputAdapter.FromComplete(matrix,names,CompleteEvidence(matrix,selected,physical,names))
        For r=0 To 1
            For c=0 To 1
                Assert.AreEqual(physical(r,c),input.Cell(r,c).Response.WorksheetColumn)
                Assert.AreEqual(selected(r,c),input.Cell(r,c).Response.SelectedColumn)
            Next
        Next
        Assert.IsNotNull(BlockedSubjectReportPolicy.Friedman(input,.05))
        Assert.IsNotNull(BlockedSubjectReportPolicy.Repeated(input,New RepeatedAnovaWorkflowOptions()))
    End Sub
    <TestMethod>
    Public Sub CompleteEvidenceRetainsSignedZeroAndDirectUnknownOrigins()
        Dim negativeZero=BitConverter.Int64BitsToDouble(Long.MinValue)
        Dim matrix As Double(,)={{negativeZero,0},{2,2}}, selected As Integer(,)={{1,5},{1,5}}, physical As Integer(,)={{2,9},{2,9}}
        Dim input=BlockedSubjectInputAdapter.FromComplete(matrix,{"A","B"},CompleteEvidence(matrix,selected,physical))
        Assert.AreEqual(Long.MinValue,BitConverter.DoubleToInt64Bits(input.Cell(0,0).Response.Value))
        Dim direct=BlockedSubjectInputAdapter.FromComplete(matrix,{"A","B"})
        Assert.AreEqual(0,direct.Cell(0,0).Response.WorksheetColumn) : Assert.AreEqual(0,direct.Cell(0,0).Response.WorksheetRow)
        Dim corrupt=New Double(,) {{0,0},{2,2}}
        Assert.ThrowsException(Of ArgumentException)(Sub() BlockedSubjectInputAdapter.FromComplete(corrupt,{"A","B"},CompleteEvidence(matrix,selected,physical)))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ValidExplicitTemporalVisitsRetainTheirOwnSourceWithGroup(calendar As Boolean)
        Dim raw=Range(New Object(,) {{"Subject","Visit","Response","Group"},{"S1",1,10,"G"},{"S1",2,11,"G"}},5,2)
        raw.DateSystem=SpreadsheetDateSystem.Excel1900
        Dim roles As New SpreadsheetRepeatedParseOptions With {.GroupColumnIndex=3,.RequireAscendingVisits=True,.InterpretVisitAsDate=calendar}
        Dim result=BlockedSubjectInputAdapter.PrepareLong(raw,roles,New BlockedSubjectOptions(),rowIds:={5,10,20},columnMap:=GapColumns(True))
        Assert.IsTrue(result.Success,String.Join(";",result.Validation.Issues.Select(Function(i) i.Message)))
        Assert.AreEqual(6,result.Data.Cell(0,0).VisitSource.WorksheetColumn)
        Assert.AreEqual(12,result.Data.Cell(0,0).GroupSource.WorksheetColumn)
        Assert.AreEqual(20,result.Data.Cell(0,1).Response.WorksheetRow)
    End Sub
    <TestMethod>
    Public Sub InvalidColumnCoordinatesAreRefusedByExistingImmutableContract()
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim column=New SpreadsheetFrameColumn("bad",0,2)
        End Sub)
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub()
            Dim column=New SpreadsheetFrameColumn("bad",1,-1)
        End Sub)
    End Sub
End Class
