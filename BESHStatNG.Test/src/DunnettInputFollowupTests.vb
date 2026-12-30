Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class DunnettInputFollowupTests
    Public Class FoundRow
        Public Property Row As Integer
    End Class
    Public Class FindArea
        Public LastRow As Integer
        Public Calls As Integer
        Public Function Cells(row As Integer,column As Integer) As Object
            Assert.AreEqual(1,row) : Assert.AreEqual(1,column) : Return Me
        End Function
        Public Function Find(What As String, After As Object, LookIn As Integer, LookAt As Integer, SearchOrder As Integer, SearchDirection As Integer, MatchCase As Boolean, MatchByte As Boolean, SearchFormat As Boolean) As Object
            Calls+=1
            Assert.AreEqual("*",What) : Assert.AreSame(Me,After)
            Assert.AreEqual(-4123,LookIn) : Assert.AreEqual(2,LookAt)
            Assert.AreEqual(1,SearchOrder) : Assert.AreEqual(2,SearchDirection)
            Assert.IsFalse(MatchCase OrElse MatchByte OrElse SearchFormat)
            Return If(LastRow=0,Nothing,New FoundRow With {.Row=LastRow})
        End Function
    End Class
    Friend Class GridReader
        Implements IGroupedRangeReader
        Public ReadOnly Cells As New Dictionary(Of String,Object)
        Public ReadOnly Reads As New List(Of String)
        Public ReadOnly Finds As New List(Of String)
        Public MaxReadRows As Integer
        Public ReadOnly Property WorkbookName As String Implements IGroupedRangeReader.WorkbookName
            Get
                Return "Book.xlsx"
            End Get
        End Property
        Public Sub Put(row As Integer,column As Integer,value As Object)
            Cells(column & ":" & row)=value
        End Sub
        Public Function Read(address As String, characterColumn As Integer) As DataObj Implements IGroupedRangeReader.Read
            Dim columns=WindowsInputRanges.Columns(address)
            Dim selected=columns.Select(Function(c) WindowsInputRanges.Qualified(c).Split("!"c).Last()).ToArray()
            Dim table=ExcelDnaDataImporter.ImportPhysicalColumns(address,selected,
                Function(a)
                    Finds.Add(a)
                    Dim col=WindowsInputRanges.Areas("'Sheet7'!" & a)(0).StartColumn
                    Dim occupied=Cells.Keys.Where(Function(k) k.StartsWith(col & ":",StringComparison.Ordinal)).Select(Function(k) Integer.Parse(k.Split(":"c)(1))).DefaultIfEmpty(0).Max()
                    Return ExcelDnaDataImporter.LastOccupiedRow(New FindArea With {.LastRow=occupied})
                End Function,
                Function(bounded)
                    Dim selection As New SpreadsheetRangeSelection
                    For Each a In bounded
                        selection.Ranges.Add(SpreadsheetRangeReference.FromAddress(a,columns(0).WorksheetName,WorkbookName))
                    Next
                    Return ExcelDnaSharedApplicationAdapter.SnapshotSelection(selection,
                        Function(reference)
                            Reads.Add(reference.QualifiedAddress)
                            MaxReadRows=Math.Max(MaxReadRows,reference.RowCount)
                            Dim raw(reference.RowCount-1,reference.ColumnCount-1) As Object
                            For row=0 To reference.RowCount-1
                                For col=0 To reference.ColumnCount-1
                                    Dim value As Object=Nothing
                                    Cells.TryGetValue((reference.StartColumn+col) & ":" & (reference.StartRow+row),value)
                                    raw(row,col)=value
                                Next
                            Next
                            Return ExcelDnaSharedApplicationAdapter.SnapshotValues(reference,raw,Nothing,Nothing,SpreadsheetDateSystem.Excel1900)
                        End Function)
                End Function)
            Dim result As New DataObj
            result.LoadCoreDataTable(table,CharCols:=characterColumn,cloneTable:=False)
            Return result
        End Function
    End Class
    Friend Shared Function Screenshot(wide As Boolean) As GridReader
        Dim reader As New GridReader
        Dim lines=IO.File.ReadAllLines(IO.Path.Combine(AppContext.BaseDirectory,"TestData","DunnettInputChart","whole-column-" & If(wide,"wide","long") & ".csv"))
        For row=0 To lines.Length-1
            Dim values=lines(row).Split(","c)
            For col=0 To values.Length-1
                Dim number As Double
                reader.Put(row+1,col+1,If(Double.TryParse(values(col),Globalization.NumberStyles.Float,Globalization.CultureInfo.InvariantCulture,number),DirectCast(number,Object),values(col)))
            Next
        Next
        Return reader
    End Function
    <TestMethod>
    Public Sub PreFixDisplayAddressThrowsButResolvedCoordinatesKeepCellParserStrict()
        Dim ex=Assert.ThrowsException(Of ArgumentException)(Sub() SpreadsheetRangeAddress.Parse("B:B"))
        Assert.AreEqual("Invalid A1 cell address: B",ex.Message)
        Assert.ThrowsException(Of ArgumentException)(Sub() SpreadsheetRangeAddress.Parse("B"))
        Dim actual=ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(1,2,1048576,1)
        Assert.AreEqual("B1:B1048576",actual)
        Assert.AreEqual(2,SpreadsheetRangeAddress.Parse(actual).StartColumn)
        Capture("root-cause",New XElement("exception",New XAttribute("type",ex.GetType().FullName),New XAttribute("message",ex.Message),New XAttribute("function","SpreadsheetRangeAddress.ParseCell; prior ToRangeReference -> FromAddress -> Parse")))
    End Sub
    <TestMethod>
    Public Sub UnqualifiedInputsUseCapturedWorksheetContextInActualValidationAndAcquisition()
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.GroupedRangeReader=Screenshot(False)
            form.optByID.Checked=True
            form.RefEdit1.InputWorksheetName=Function() "Sheet7"
            form.RefEdit2.InputWorksheetName=Function() "Sheet7"
            form.RefEdit1.txtAddress.Text="$B:$B" : form.RefEdit2.txtAddress.Text="$A:$A"
            Dim validated As New List(Of String)
            form.DunnettInputReferenceCheck=Function(address,singleColumn)
                                                  validated.Add(address) : Return False
                                              End Function
            Assert.IsFalse(form.ValidateDunnettInputReferences())
            CollectionAssert.AreEqual(New String(){"'Sheet7'!$B:$B","'Sheet7'!$A:$A"},validated.ToArray())
            Dim message="",data=form.getDataMultipleGroups(message)
            Assert.IsNotNull(data,message)
            Assert.AreEqual(3,data.X.Length)
            form.RefEdit2.InputWorksheetName=Function() "Other"
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.getDataMultipleGroups(message))
            form.RefEdit2.InputWorksheetName=Function() ""
            Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() form.getDataMultipleGroups(message))
        End Using
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ScreenshotWholeColumnsMatchBoundedOrdinaryLegacyAndDunnettThroughActualForm(wide As Boolean)
        Dim workflows As New List(Of AnovaGroupedWorkflowResult), inputs As New List(Of AssumptionReportInput)
        For Each whole In {False,True}
            Dim reader=Screenshot(wide), errorText=""
            Using form As New UibyID(HelpTopic.OneWayANOVA)
                form.GroupedRangeReader=reader
                form.optByColumn.Checked=wide : form.optByID.Checked=Not wide
                form.RefEdit1.txtAddress.Text=If(whole,"'Sheet7'!$B:$B","'Sheet7'!B1:B19")
                form.RefEdit2.txtAddress.Text=If(wide,If(whole,"'Sheet7'!$A:$C","'Sheet7'!A1:C7"),If(whole,"'Sheet7'!$A:$A","'Sheet7'!A1:A19"))
                Dim data=form.getDataMultipleGroups(errorText)
                Assert.IsNotNull(data,errorText)
                CollectionAssert.AreEqual(New Integer(){6,6,6},data.X.Select(Function(g) g.Length).ToArray())
                Dim expected={212.0/3,84.0,-55.0}
                For i=0 To 2 : Assert.AreEqual(expected(i),data.X(i).Average(),1.0E-12) : Next
                Dim input=WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data) : inputs.Add(input)
                Assert.IsTrue(input.Sources.Any(Function(s) s.WorksheetRow=If(wide,7,19)))
                Dim ordinary=WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,tukey:=True,gamesHowell:=True,lsd:=True,bonferroni:=True))
                Assert.IsNull(ordinary.Dunnett)
                'Actual Designer button -> same form acquisition -> actual admission -> explicit control.
                form.DunnettChoiceAcquisition=Function(ByRef message As String) WindowsAnovaWorkflowAdapter.CaptureDunnettInput(form.getDataMultipleGroups(message))
                form.DunnettChoiceFault=Sub(fault) Assert.Fail(fault.ToString())
                form.ckDunnett.Checked=True : DunnettPreparationAdapterTests.ClickLoad(form)
                Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
                form.cmbDunnettControl.SelectedIndex=2
                Dim options=form.CreateDunnettGuiOptions()
                form.ValidateDunnettGuiRequest(options,input,0.05)
                Dim workflow=WindowsAnovaWorkflowAdapter.AnalyzeGrouped(data,New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova,tukey:=True,gamesHowell:=True,lsd:=True,bonferroni:=True,dunnett:=options))
                Assert.AreEqual(15.0,workflow.Dunnett.Result.DegreesOfFreedom)
                Assert.AreEqual(306238.0/45,workflow.Dunnett.Result.MeanSquareError,1.0E-9)
                Assert.AreEqual(306238.0/3,workflow.Dunnett.Result.MeanSquareError*15,1.0E-8)
                For i=0 To ordinary.LegacyAnalysis.Tables.Count-1 : CollectionAssert.AreEqual(ordinary.LegacyAnalysis.Tables(i).Values,workflow.LegacyAnalysis.Tables(i).Values) : Next
                workflows.Add(workflow)
                Assert.AreEqual(If(wide,7,19),reader.MaxReadRows)
                Dim capture As New XElement("acquisition",reader.Reads.Select(Function(a) New XElement("read",a)),New XElement("df",15),New XElement("mse",workflow.Dunnett.Result.MeanSquareError),New XElement("critical",workflow.Dunnett.Result.Critical))
                For i=0 To data.X.Length-1
                    capture.Add(New XElement("group",New XAttribute("id","admitted:" & i),New XAttribute("label",data.varNames(i)),New XAttribute("count",data.X(i).Length),New XAttribute("mean",data.X(i).Average()),String.Join(",",data.X(i).Select(Function(v) v.ToString("R",Globalization.CultureInfo.InvariantCulture)))))
                Next
                For Each row In workflow.Dunnett.Result.Comparisons
                    capture.Add(New XElement("comparison",New XAttribute("id",row.Group.Id),New XAttribute("difference",row.Difference),New XAttribute("SE",row.StandardError),New XAttribute("t",row.Statistic),New XAttribute("p",row.AdjustedProbability.Value),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper),New XAttribute("reject",row.Reject)))
                Next
                Dim chartDiagnostic="",chart=DunnettMcp.Prepare(workflow.Dunnett.Result,chartDiagnostic),shape As New DunnettMcpFollowupTests.DunnettPlotShape
                Assert.IsNotNull(chart,chartDiagnostic)
                graphics.MultipleComparisonPlotExcel.RenderMcp(chart,314,987,560,Function() shape)
                capture.Add(New XElement("MCP",New XAttribute("title",shape.Chart.ChartTitle.Text),New XAttribute("series",shape.Chart.Collection.Count),New XAttribute("marker",shape.Chart.Collection.Items(0).MarkerStyle)))
                DunnettInputFollowupTests.Capture("screenshot-" & wide & "-" & whole,capture)
            End Using
        Next
        For i=0 To 2 : CollectionAssert.AreEqual(inputs(0).Groups(i),inputs(1).Groups(i)) : Next
        For i=0 To workflows(0).LegacyAnalysis.Tables.Count-1 : CollectionAssert.AreEqual(workflows(0).LegacyAnalysis.Tables(i).Values,workflows(1).LegacyAnalysis.Tables(i).Values) : Next
        For i=0 To 1
            Dim a=workflows(0).Dunnett.Result.Comparisons(i),b=workflows(1).Dunnett.Result.Comparisons(i)
            CollectionAssert.AreEqual(New Double(){a.Difference,a.StandardError,a.AdjustedProbability.Value,a.Lower,a.Upper},New Double(){b.Difference,b.StandardError,b.AdjustedProbability.Value,b.Lower,b.Upper})
            Assert.AreEqual(a.Reject,b.Reject)
        Next
        For i=0 To workflows(0).ComparisonPlots.Count-1
            CollectionAssert.AreEqual(workflows(0).ComparisonPlots(i).Estimates,workflows(1).ComparisonPlots(i).Estimates)
            CollectionAssert.AreEqual(workflows(0).ComparisonPlots(i).LowerLimits,workflows(1).ComparisonPlots(i).LowerLimits)
            CollectionAssert.AreEqual(workflows(0).ComparisonPlots(i).UpperLimits,workflows(1).ComparisonPlots(i).UpperLimits)
        Next
    End Sub
    <DataTestMethod>
    <DataRow(True, "en-US")> <DataRow(False, "sk-SK")>
    Public Sub CatalystThroughNativeAcquisitionAndRecordedChart(wide As Boolean, cultureName As String)
        Dim originalCulture = Globalization.CultureInfo.CurrentCulture
        Dim originalUi = Globalization.CultureInfo.CurrentUICulture
        Try
            Dim culture = Globalization.CultureInfo.GetCultureInfo(cultureName)
            Globalization.CultureInfo.CurrentCulture = culture
            Globalization.CultureInfo.CurrentUICulture = culture
            Dim reader As New GridReader
            Dim names = {"Control", "Catalyst 1", "Catalyst 2", "Catalyst 3"}
            Dim observations = {New Double() {50.7, 51.5, 49.2, 53.1, 52.7},
                New Double() {54.1, 53.8, 53.1, 52.5, 54}, New Double() {52.7, 53.9, 57, 54.1, 52.5},
                New Double() {51.2, 50.8, 49.7, 48, 47.2}}
            If Not wide Then
                reader.Put(1, 2, "ID")
                reader.Put(1, 3, "Value")
            End If
            For g = 0 To 3
                If wide Then reader.Put(1, g + 2, names(g))
                For j = 0 To 4
                    If wide Then
                        reader.Put(j + 2, g + 2, observations(g)(j))
                    Else
                        reader.Put(g * 5 + j + 2, 2, names(g))
                        reader.Put(g * 5 + j + 2, 3, observations(g)(j))
                    End If
                Next
            Next
            Using form As New UibyID(HelpTopic.OneWayANOVA)
                form.GroupedRangeReader = reader
                form.optByColumn.Checked = wide
                form.optByID.Checked = Not wide
                If Not wide Then form.RefEdit1.txtAddress.Text = "'Data'!B1:B21"
                form.RefEdit2.txtAddress.Text = If(wide, "'Data'!B1:E6", "'Data'!C1:C21")
                Dim errorText = ""
                Dim grouped = form.getDataMultipleGroups(errorText)
                Assert.IsNotNull(grouped, errorText)
                Dim input = WindowsAnovaWorkflowAdapter.CaptureDunnettInput(grouped)
                CollectionAssert.AreEqual(names, input.Names)
                For i = 0 To 3
                    CollectionAssert.AreEqual(observations(i), input.Groups(i))
                Next
                form.DunnettChoiceAcquisition = Function(ByRef message As String) WindowsAnovaWorkflowAdapter.CaptureDunnettInput(form.getDataMultipleGroups(message))
                form.DunnettChoiceFault = Sub(fault) Assert.Fail(fault.ToString())
                form.ckDunnett.Checked = True
                DunnettPreparationAdapterTests.ClickLoad(form)
                form.cmbDunnettControl.SelectedIndex = 0
                Dim options As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.OneWayAnova, form.CreateDunnettGuiOptions(),
                    If(wide, Nothing, New HsuMcbOptions(BestDirection.HighestMean, True)), tukey:=Not wide, lsd:=Not wide, bonferroni:=Not wide)
                Dim workflow = WindowsAnovaWorkflowAdapter.AnalyzeGrouped(grouped, options)
                Dim result = workflow.Dunnett.Result
                Assert.IsTrue(result.Available, result.Diagnostic)
                Assert.AreEqual(2.30075, result.MeanSquareError, 1.0E-12)
                If Not wide Then
                    Assert.IsTrue(workflow.HsuMcb.Result.Available, workflow.HsuMcb.Result.Diagnostic)
                    Assert.AreEqual(result.MeanSquareError, workflow.HsuMcb.Result.MeanSquareError)
                End If
                Dim chartDiagnostic = "", chart = DunnettMcp.Prepare(result, chartDiagnostic)
                Assert.IsNotNull(chart, chartDiagnostic)
                Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
                graphics.MultipleComparisonPlotExcel.RenderMcp(chart, 314, 987, 560, Function() shape)
                Assert.AreEqual(2, shape.Chart.Collection.Count)
                Dim points = shape.Chart.Collection.Items(0), zero = shape.Chart.Collection.Items(1)
                CollectionAssert.AreEqual(New Double() {0, 0}, DirectCast(zero.XValues, Double()))
                Dim report = workflow.Dunnett.Tables(1).Artifact.Model
                Dim capture As New XElement("catalyst", New XAttribute("layout", If(wide, "Column", "ID")), New XAttribute("culture", cultureName),
                    New XAttribute("mse", result.MeanSquareError), New XAttribute("critical", result.Critical), New XAttribute("zero", "0,0"))
                For i = 0 To 2
                    Dim row = result.Comparisons(i), r = report.TitleRows + report.HeaderTopRows + i
                    Assert.AreEqual(i = 1, row.Reject)
                    Assert.IsInstanceOfType(report.Values(r, 7), GetType(Double))
                    Assert.AreEqual(row.AdjustedProbability.Value, CDbl(report.Values(r, 7)))
                    Assert.AreEqual(row.Difference, DirectCast(points.XValues, Double())(i))
                    Assert.AreEqual(row.Upper, row.Difference + points.Plus(i), 1.0E-15)
                    Assert.AreEqual(row.Lower, row.Difference - points.Minus(i), 1.0E-15)
                    StringAssert.Contains(points.Labels(i).DataLabel.Text, row.Group.Label)
                    StringAssert.Contains(points.Labels(i).DataLabel.Text, row.Group.Id)
                    capture.Add(New XElement("comparison", New XAttribute("id", row.Group.Id), New XAttribute("label", points.Labels(i).DataLabel.Text),
                        New XAttribute("p", row.AdjustedProbability.Value), New XAttribute("lower", row.Lower), New XAttribute("upper", row.Upper),
                        New XAttribute("reject", row.Reject)))
                Next
                DunnettInputFollowupTests.Capture("catalyst-" & cultureName, capture)
            End Using
        Finally
            Globalization.CultureInfo.CurrentCulture = originalCulture
            Globalization.CultureInfo.CurrentUICulture = originalUi
        End Try
    End Sub

    Friend Shared Sub Capture(name As String, content As XElement)
        Dim directory=Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
        If String.IsNullOrEmpty(directory) Then Return
        IO.Directory.CreateDirectory(directory)
        Dim document As New XDocument(content)
        document.Save(IO.Path.Combine(directory,name & ".xml"))
    End Sub
    <DataTestMethod> <DataRow("'Joe''s sheet'!$AA:$AA",27)> <DataRow("'S,!x'!XFD:XFD",16384)> <DataRow("Sheet7!A:C",1)>
    Public Sub InputGrammarPreservesQuotedIdentityAndRealColumnSpan(address As String,column As Integer)
        Dim areas=WindowsInputRanges.Areas(address)
        Assert.AreEqual(column,areas(0).StartColumn)
        Assert.AreEqual(1048576,areas(0).EndRow)
        If column=1 Then Assert.AreEqual(3,areas(0).ColumnCount)
        Assert.AreEqual(areas(0).WorksheetName,WindowsInputRanges.Areas(WindowsInputRanges.Qualified(WindowsInputRanges.Columns(address)(0)))(0).WorksheetName)
    End Sub
    <DataTestMethod> <DataRow("Sheet7!XFE:XFE")> <DataRow("Sheet7!B")> <DataRow("Sheet7!A0:A2")> <DataRow("Sheet7!B:A")> <DataRow("'Bad!A:A")> <DataRow("Sheet7!A1:A1048577")>
    Public Sub MalformedOutOfBoundsAndBareColumnTokensRemainInvalid(address As String)
        Try
            WindowsInputRanges.Areas(address)
        Catch ex As ArgumentException
            Return
        End Try
        Assert.Fail("Expected a reference validation diagnostic.")
    End Sub
    <TestMethod>
    Public Sub CommonRowSpanRetainsInteriorMissingAndDifferentLastRowsAndFiniteBudget()
        Dim reader=Screenshot(False),errorText=""
        reader.Put(30,1,999) 'No group on this row: must not shift/zip values.
        Dim data=WindowsInputRanges.AcquireGrouped(True,"Sheet7!B:B","Sheet7!A:A","Book.xlsx",AddressOf reader.Read,errorText)
        Assert.IsNotNull(data,errorText) : Assert.AreEqual(30,reader.MaxReadRows)
        Assert.AreEqual(18,data.X.Sum(Function(g) g.Length))
        reader=Screenshot(False) : reader.Put(4999,1,25) : reader.Put(4999,2,"Untreated")
        data=WindowsInputRanges.AcquireGrouped(True,"Sheet7!B:B","Sheet7!A:A","Book.xlsx",AddressOf reader.Read,errorText)
        Assert.IsNotNull(data,errorText) : Assert.AreEqual(7,data.X(2).Length) : Assert.AreEqual(4999,reader.MaxReadRows)
        reader.Put(6000,1,1) : reader.Reads.Clear()
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsInputRanges.AcquireGrouped(True,"Sheet7!B:B","Sheet7!A:A","Book.xlsx",AddressOf reader.Read,errorText))
        Assert.AreEqual(0,reader.Reads.Count,"Budget rejected before any value payload.")
        Dim invalid=Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsInputRanges.AcquireGrouped(True,"Other!B:B","Sheet7!A:A","Book.xlsx",AddressOf reader.Read,errorText))
        Assert.AreEqual(UserFaultCodes.InvalidInput,UserFaultMapper.FromException(invalid).Code)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsInputRanges.AcquireGrouped(True,"'[Other.xlsx]Sheet7'!B:B","Sheet7!A:A","Book.xlsx",AddressOf reader.Read,errorText))
    End Sub
    <TestMethod>
    Public Sub WideIndependentCountsEmptyGroupsAndFormulaEmptyTailKeepAdmissionPolicy()
        Dim reader=Screenshot(True),errorText=""
        reader.Cells.Remove("1:3") 'Interior missing cell, not row compaction.
        reader.Put(9,2,17)
        reader.Put(20,2,"") 'Formula-empty tail is occupied for acquisition, missing for admission.
        For row=2 To 7 : reader.Cells.Remove("3:" & row) : Next
        Dim data=WindowsInputRanges.AcquireGrouped(False,"","Sheet7!A:C","Book.xlsx",AddressOf reader.Read,errorText)
        Assert.IsNotNull(data,errorText)
        CollectionAssert.AreEqual(New Integer(){5,7},data.X.Select(Function(g) g.Length).ToArray())
        Assert.IsTrue(reader.Reads.Any(Function(a) a.EndsWith("B1:B20",StringComparison.Ordinal)))
        Assert.AreEqual(20,reader.MaxReadRows)
        Dim area As New FindArea With {.LastRow=0}
        Assert.AreEqual(1,ExcelDnaDataImporter.LastOccupiedRow(area))
        Assert.AreEqual(1,area.Calls,"Formatting-only occupancy is never requested.")
        Dim identity=WindowsInputRanges.Qualifier("'Joe''!s sheet'!AA:AA")
        Assert.AreEqual("Joe'!s sheet",identity.WorksheetName)
        Assert.AreEqual("Book.xlsx",WindowsInputRanges.Qualifier("'[Book.xlsx]Joe''s'!A:A").WorkbookName)
    End Sub
    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub EmptyOrOneAdmittedGroupLoadUsesRealAcquisitionAndRemainsRetryable(oneGroup As Boolean)
        Dim reader As New GridReader
        If oneGroup Then
            reader.Put(1,1,"Only") : reader.Put(2,1,1) : reader.Put(3,1,2)
        End If
        Using form As New UibyID(HelpTopic.OneWayANOVA)
            form.GroupedRangeReader=reader
            form.optByColumn.Checked=True
            form.RefEdit2.txtAddress.Text="Sheet7!A:C"
            form.ckDunnett.Checked=True
            Dim faults As New List(Of Exception)
            form.DunnettChoiceFault=Sub(ex) faults.Add(ex)
            form.DunnettChoiceAcquisition=Function(ByRef message As String)
                                                Dim data=form.getDataMultipleGroups(message)
                                                Return If(data Is Nothing,Nothing,WindowsAnovaWorkflowAdapter.CaptureDunnettInput(data))
                                            End Function
            DunnettPreparationAdapterTests.ClickLoad(form)
            Assert.AreEqual(1,faults.Count)
            Assert.IsFalse(String.IsNullOrWhiteSpace(faults(0).Message))
            Assert.AreEqual(0,form.cmbDunnettControl.Items.Count)
            Assert.IsTrue(form.btDunnettChoices.Enabled)
            Assert.IsTrue(form.ckDunnett.Checked)
            form.GroupedRangeReader=Screenshot(True)
            DunnettPreparationAdapterTests.ClickLoad(form)
            Assert.AreEqual(3,form.cmbDunnettControl.Items.Count)
            Assert.AreEqual(-1,form.cmbDunnettControl.SelectedIndex)
        End Using
    End Sub
End Class
