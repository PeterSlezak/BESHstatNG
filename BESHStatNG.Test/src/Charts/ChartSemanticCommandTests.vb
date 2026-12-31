Option Explicit On
Option Strict On
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports System.Xml.Linq
Imports BESHStatNG
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Agreement
Imports BESHStatNG.Core.CausalInference
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ChartSemanticCommandTests
    Private NotInheritable Class GridWriter
        Inherits ExcelDnaResultWriter
        Private ReadOnly cells As Dictionary(Of Tuple(Of Integer,Integer),Object)
        Friend ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Friend Sub New(cells As Dictionary(Of Tuple(Of Integer,Integer),Object),startRow As Integer)
            MyBase.New(startRow,1)
            Me.cells=cells
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
            Assert.IsNull(Global.BESHStatNG.AppInfrastructure.AppGlobals.app)
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock,presentation As ResultTablePresentationIntent,numberFormat As String,alpha As Double?,autoFit As Boolean,Optional bounds As OutputRectangle=Nothing)
            Blocks.Add(block)
            For row=0 To block.Model.RowCount-1
                For column=0 To block.Model.ColumnCount-1
                    Dim key=Tuple.Create(block.StartRow+row,block.StartColumn+column)
                    Assert.IsFalse(cells.ContainsKey(key),"Optional-chart warning must not overwrite previously written source cells.")
                    cells.Add(key,block.Model.Values(row,column))
                Next
            Next
        End Sub
    End Class

    <DataTestMethod><DataRow("alt")><DataRow("label")><DataRow("oversize")><DataRow("too-long")>
    Public Sub LovePlotOptionalFailureAppendsWarningAfterExactSourceCells(kind As String)
        Dim count=If(kind="oversize",76,1),label=If(kind="oversize",New String("Ω"c,240),If(kind="too-long",New String("Ω"c,241),"Synthetic covariate"))
        Dim rows=Enumerable.Range(0,count).Select(Function(index) New PsmLovePlotRow With {.VariableName=label,.SmdBefore=.3,.SmdAfterMatching=.04,.SmdAfterWeighting=Double.NaN,.Threshold=.2,.Flag="reported flag"}).ToList()
        Dim projection As New PsmLovePlotProjection(rows)
        Dim sourceTable=Global.BESHStatNG.Core.CausalInference.PsmFormattedResultTables.MatrixToResultTable("Love plot source data",projection.BuildDataTable(),"Synthetic source semantics")
        Dim cells As New Dictionary(Of Tuple(Of Integer,Integer),Object),first As New GridWriter(cells,1)
        Dim source As New List(Of ResultTable) From {sourceTable}
        Dim initialTables As New ProcessListofResultTables(source)
        initialTables.writeToSheet(first,True)
        Dim preserved=cells.ToDictionary(Function(item) item.Key,Function(item) item.Value)
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText=kind="alt"}
        shape.Chart.Collection.FailLabel=kind="label"
        shape.Chart.Collection.FailLabelsForAllSeries=kind="label"
        Try
            Ui20PropensityScoreMatching.CreateLovePlotAfterSource(sourceTable,Function(column)
                Assert.IsTrue(preserved.Count>0,"Source table must be written before chart placement is resolved.")
                Assert.AreEqual(sourceTable.TotalCols+2,column)
                Return 842.0
            End Function,Sub(left)
                Assert.AreEqual(842.0,left)
                graphics.PsmLovePlotExcel.RenderPreparedChart(New PsmLoveChartSpec(projection),420,Function(height)
                    shape.Left=CSng(left) : shape.Height=CSng(height) : Return shape
                End Function)
            End Sub)
            Assert.Fail("Synthetic annotation failure must reach the chart-only warning path.")
        Catch failure As InvalidOperationException
            Dim warning As New ResultTable
            warning.AddTitle("Love plot chart warning") : warning.SetBody(New Object(,) {{"Chart unavailable after annotation failure"}})
            Ui20PropensityScoreMatching.WriteLovePlotWarningAfterSource(sourceTable,warning,Sub(tables,startRow)
                Assert.AreEqual(sourceTable.TotalRows+3,startRow)
                Dim writer As New GridWriter(cells,startRow)
                Dim warningTables As New ProcessListofResultTables(tables)
                warningTables.writeToSheet(writer,True)
                Assert.AreEqual(startRow,writer.Blocks(0).StartRow)
            End Sub)
        End Try
        Assert.AreEqual(If(kind="alt" OrElse kind="label",1,0),shape.DeleteCount)
        For Each item In preserved
            Assert.AreEqual(item.Value,cells(item.Key))
            If TypeOf item.Value Is Double Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(CDbl(item.Value)),BitConverter.DoubleToInt64Bits(CDbl(cells(item.Key))))
        Next
        Assert.IsTrue(cells.Keys.Any(Function(key) key.Item1>=sourceTable.TotalRows+3))
    End Sub

    <TestMethod>
    Public Sub OriginalDunnettPointMarkerSetterFaultRollsBackOnlyOwnedShape()
        Dim result=DunnettPlotTests.RetainedWorked(.01).Result,diagnostic=""
        Dim data=DunnettMcp.Prepare(result,diagnostic),existing As New DunnettMcpFollowupTests.DunnettPlotShape,owned As New DunnettMcpFollowupTests.DunnettPlotShape
        owned.Chart.Collection.FailMarker=True
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned,description:=ComparisonChartPolicy.DescribeDunnett(result),pointMarkerStyles:=DunnettMcp.MarkerStyles(result)))
        Assert.AreEqual(1,owned.Chart.Collection.Items(0).Labels(0).MarkerWrites)
        Assert.AreEqual(0,owned.AlternativeTextWrites)
        Assert.AreEqual(1,owned.DeleteCount) : Assert.AreEqual(0,existing.DeleteCount)
    End Sub

    Public Class FailingTitle
        Public Property Text As String
            Get
                Return ""
            End Get
            Set(value As String)
                Throw New InvalidOperationException("synthetic required title failure")
            End Set
        End Property
    End Class
    Public Class FailingTitleChart
        Public Property HasTitle As Boolean
        Public ReadOnly Property ChartTitle As New FailingTitle
    End Class
    Public Class FailingTitleShape
        Public ReadOnly Property Chart As New FailingTitleChart
        Public DeleteCount As Integer
        Public Sub Delete()
            DeleteCount+=1
        End Sub
    End Class

    <TestMethod>
    Public Sub RequiredAgreementTitleFailureUsesActualSemanticCommandsAndOwnedCleanup()
        Dim owned As New FailingTitleShape,prior As New FailingTitleShape
        Assert.ThrowsException(Of InvalidOperationException)(Sub() AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() owned,
            Sub(value) AgreementPlotExcelCompatibility.ApplyTitles(value.Chart,"Bland-Altman agreement","Mean of methods","Test minus reference"),Sub(value) value.Delete()))
        Assert.AreEqual(1,owned.DeleteCount) : Assert.AreEqual(0,prior.DeleteCount)
        Dim valid As New DunnettMcpFollowupTests.DunnettPlotShape
        AgreementPlotExcelCompatibility.ApplyTitles(valid.Chart,AgreementPlotPolicy.DisplayTitle("","Lin concordance plot"),"Reference Ω","Test & result")
        Assert.AreEqual("Lin concordance plot",valid.Chart.ChartTitle.Text)
        Assert.AreEqual("Reference Ω",valid.Chart.X.AxisTitle.Text)
        Assert.AreEqual("Test & result",valid.Chart.Y.AxisTitle.Text)
    End Sub

    <TestMethod>
    Public Sub AgreementNeutralConcordancePayloadDrivesNativeReferenceAndRollback()
        Dim input = AgreementPairPreparation.FromNumericArrays({1.0, 2.0, 3.0, 4.0, 5.0}, {2.0, 3.0, 5.0, 6.0, 9.0}, "Reference", "Test").Data
        Dim report = AgreementExecution.LinConcordance(input, New LinRequestSelection(New LinConcordanceOptions(), True, False, False))
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        shape.Chart.Collection.NewSeries()
        AgreementPlotExcelCompatibility.DrawPreparedPlot(shape.Chart, report.Plot, Sub(text) shape.AlternativeText = text)
        Assert.AreEqual(2, shape.Chart.Collection.Count)
        Assert.AreEqual(1.0, shape.Chart.X.MinimumScale)
        Assert.AreEqual(9.0, shape.Chart.Y.MaximumScale)
        Assert.AreEqual("Reference", shape.Chart.X.AxisTitle.Text)
        Assert.AreEqual("Test", shape.Chart.Y.AxisTitle.Text)
        Assert.IsTrue(shape.Chart.HasLegend)
        StringAssert.Contains(shape.AlternativeText, "common axis limits")
        Dim identity = shape.Chart.Collection.Items(1)
        CollectionAssert.AreEqual(report.Plot.Series(1).XValues.ToArray(), DirectCast(identity.XValues, Double()))
        CollectionAssert.AreEqual(report.Plot.Series(1).YValues.ToArray(), DirectCast(identity.Values, Double()))

        Dim failing As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText = True}
        failing.Chart.Collection.NewSeries()
        Assert.ThrowsException(Of InvalidOperationException)(Sub() AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() failing,
            Sub(chartOwner) AgreementPlotExcelCompatibility.DrawPreparedPlot(chartOwner.Chart, report.Plot, Sub(text) chartOwner.AlternativeText = text),
            Sub(chartOwner) chartOwner.Delete()))
        Assert.AreEqual(1, failing.DeleteCount)
        Assert.AreEqual(0, shape.DeleteCount)
    End Sub

    <DataTestMethod>
    <DataRow("decline")>
    <DataRow("approve")>
    <DataRow("chart failure")>
    Public Sub PassingBablokBoundReportUsesNativeConsentTableAndChartOrder(outcome As String)
        Dim x = {1.0, 2.0, 3.0, 4.0, 5.0}
        Dim y = {2.0, 3.0, 5.0, 6.0, 9.0}
        Dim input = AgreementPairPreparation.FromNumericArrays(x, y, "Reference", "Test").Data
        Dim model As New PassinbBablok(x, y, "Reference", "Test")
        model.PassingBablokCI()
        Dim report = AgreementExecution.PassingBablokReport(input, model)
        Dim tables = report.TablesForWriter()
        Dim dimensions As New ProcessListofResultTables(tables)
        Dim writer As New GridWriter(New Dictionary(Of Tuple(Of Integer, Integer), Object), 1)
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText = outcome = "chart failure"}
        Dim other As New DunnettMcpFollowupTests.DunnettPlotShape
        Dim checks = 0
        Dim charts = 0

        Dim deliver As Action = Sub()
            Ui9ANOVA2nested.WritePassingBablokOutput(tables, writer,
                Function(rows, cols)
                    checks += 1
                    Assert.AreEqual(dimensions.TotRows + tables.Count + tables.Count - 1, rows)
                    Assert.AreEqual(dimensions.TotCols, cols)
                    Assert.AreEqual(0, writer.Blocks.Count)
                    Assert.AreEqual(0, charts)
                    Return outcome <> "decline"
                End Function,
                Sub()
                    charts += 1
                    Assert.IsTrue(writer.Blocks.Count >= tables.Count)
                    AgreementPlotExcelCompatibility.RenderOwnedReferences(
                        Function()
                            owned.Chart.Collection.NewSeries()
                            Return owned
                        End Function,
                        Sub(shape) AgreementPlotExcelCompatibility.DrawPreparedPlot(shape.Chart, report.Plot,
                                                                                   Sub(text) shape.AlternativeText = text),
                        Sub(shape) shape.Delete())
                End Sub)
        End Sub

        If outcome = "chart failure" Then
            Assert.ThrowsException(Of InvalidOperationException)(deliver)
        Else
            deliver()
        End If
        Assert.AreEqual(1, checks)
        Assert.AreEqual(0, other.DeleteCount)
        If outcome = "decline" Then
            Assert.AreEqual(0, charts)
            Assert.AreEqual(0, writer.Blocks.Count)
            Assert.AreEqual(0, owned.Chart.Collection.Count)
            Return
        End If
        Assert.AreEqual(1, charts)
        Assert.IsTrue(writer.Blocks.Count >= tables.Count)
        Assert.AreEqual(If(outcome = "chart failure", 1, 0), owned.DeleteCount)
        Assert.AreEqual(3, owned.Chart.Collection.Count)
        CollectionAssert.AreEqual(New Double() {1.75, 8.25}, DirectCast(owned.Chart.Collection.Items(1).Values, Double()))
        CollectionAssert.AreEqual(New Double() {1.0, 5.0}, DirectCast(owned.Chart.Collection.Items(2).Values, Double()))
        Assert.AreEqual("Reference", owned.Chart.X.AxisTitle.Text)
        Assert.AreEqual("Test", owned.Chart.Y.AxisTitle.Text)
    End Sub

    <DataTestMethod><DataRow("nan")><DataRow("infinite")><DataRow("negative")>
    Public Sub LovePlotInvalidPositionAfterTableCannotCreateOrOverlapAChart(kind As String)
        Dim table As New ResultTable
        table.SetBody(New Object(,) {{"variable",.3,.04,Nothing,.2}})
        Dim reads=0,draws=0
        Assert.ThrowsException(Of InvalidOperationException)(Sub() Ui20PropensityScoreMatching.CreateLovePlotAfterSource(table,Function(column)
            reads+=1 : Assert.AreEqual(7,column)
            Return If(kind="nan",Double.NaN,If(kind="infinite",Double.PositiveInfinity,-1.0))
        End Function,Sub(left) draws+=1))
        Assert.AreEqual(1,reads) : Assert.AreEqual(0,draws)
    End Sub

    <TestMethod>
    Public Sub StoredDecisionSwapWithIdenticalEndpointsChangesNativeStatusNotGeometry()
        Dim treatment As New Global.BESHStatNG.Core.parametric.DunnettGroup("t","Same label",2,0,1)
        Dim control As New Global.BESHStatNG.Core.parametric.DunnettGroup("c","Same label",2,0,1)
        Dim first As New Global.BESHStatNG.Core.parametric.DunnettComparison(treatment,0,1,0,New Global.BESHStatNG.Core.parametric.DunnettProbability(.7,0,True,"",0),2,2,2,.05)
        Dim second As New Global.BESHStatNG.Core.parametric.DunnettComparison(treatment,0,1,3,New Global.BESHStatNG.Core.parametric.DunnettProbability(.01,0,True,"",0),2,2,2,.05)
        Dim third As New Global.BESHStatNG.Core.parametric.DunnettComparison(treatment,5,1,5,New Global.BESHStatNG.Core.parametric.DunnettProbability(.01,0,True,"",0),2,2,2,.05)
        Dim labels As New List(Of String),markers As New List(Of Integer),counter=0
        For Each row In {first,second,third}
            Dim result As New Global.BESHStatNG.Core.parametric.DunnettResult({treatment,control},control,.05,2,1,2,2,2,{row},"")
            Dim diagnostic="",data=DunnettMcp.Prepare(result,diagnostic),shape As New DunnettMcpFollowupTests.DunnettPlotShape
            graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() shape,description:=ComparisonChartPolicy.DescribeDunnett(result),pointMarkerStyles:=DunnettMcp.MarkerStyles(result))
            CollectionAssert.AreEqual(New Double(){If(counter<2,0.0,5.0)},DirectCast(shape.Chart.Collection.Items(0).XValues,Double()))
            CollectionAssert.AreEqual(New Double(){2},shape.Chart.Collection.Items(0).Plus)
            CollectionAssert.AreEqual(New Double(){2},shape.Chart.Collection.Items(0).Minus)
            labels.Add(shape.Chart.Collection.Items(0).Labels(0).DataLabel.Text.Replace(vbLf," "))
            markers.Add(shape.Chart.Collection.Items(0).Labels(0).MarkerStyle)
            StringAssert.Contains(shape.Chart.ChartTitle.Text,"Square: reject; circle: do not reject; diamond: unresolved")
            DunnettInputFollowupTests.Capture("semantic-decision-" & counter.ToString(Globalization.CultureInfo.InvariantCulture),New XElement("native-semantic-command",New XAttribute("description",shape.AlternativeText),New XAttribute("title",shape.Chart.ChartTitle.Text),New XAttribute("label",labels.Last()),New XAttribute("marker",markers.Last()),New XAttribute("estimate",row.Difference),New XAttribute("lower",row.Lower),New XAttribute("upper",row.Upper)))
            counter+=1
        Next
        StringAssert.Contains(labels(0),"Do not reject difference = 0")
        StringAssert.Contains(labels(1),"Numerically unresolved")
        StringAssert.Contains(labels(1),"stored strict decision: Reject difference = 0")
        StringAssert.Contains(labels(2),"Reject difference = 0")
        CollectionAssert.AreEqual(New Integer(){8,2,1},markers.ToArray())
    End Sub

    <TestMethod>
    Public Sub MaximumDunnettLabelBandsRemainBoundedWithAllOriginalIdsAndStatuses()
        Dim control As New Global.BESHStatNG.Core.parametric.DunnettGroup("control",New String("Ω"c,230),2,0,1)
        Dim groups=Enumerable.Range(0,20).Select(Function(index) New Global.BESHStatNG.Core.parametric.DunnettGroup("g" & index,New String("Ž"c,230),2,5,1)).ToArray()
        Dim rows=groups.Select(Function(group) New Global.BESHStatNG.Core.parametric.DunnettComparison(group,5,1,5,New Global.BESHStatNG.Core.parametric.DunnettProbability(.01,0,True,"",0),2,2,2,.05)).ToArray()
        Dim result As New Global.BESHStatNG.Core.parametric.DunnettResult(groups.Concat({control}).ToArray(),control,.05,21,1,2,2,2,rows,"")
        Dim diagnostic="",data=DunnettMcp.Prepare(result,diagnostic),shape As New DunnettMcpFollowupTests.DunnettPlotShape
        Assert.IsNotNull(data,diagnostic)
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() shape,description:=ComparisonChartPolicy.DescribeDunnett(result),pointMarkerStyles:=DunnettMcp.MarkerStyles(result))
        Assert.IsTrue(shape.Height<=6000)
        Dim band=(CDbl(shape.Height)-150)/20
        For index=0 To rows.Length-1
            Dim label=shape.Chart.Collection.Items(0).Labels(index).DataLabel.Text
            Assert.IsTrue(label.Split(ChrW(10)).All(Function(line) line.Length<=40))
            Assert.IsTrue(band>=label.Split(ChrW(10)).Length*11+12,"Measured 8pt label line bands must not overlap adjacent rows.")
            StringAssert.Contains(label,rows(index).Group.Id)
            Assert.AreEqual(1,shape.Chart.Collection.Items(0).Labels(index).MarkerStyle)
        Next
    End Sub

    <TestMethod>
    Public Sub LoveLabelsRemainWhenAdjustedSmdIsUnavailable()
        Dim source As New List(Of PsmLovePlotRow) From {
            New PsmLovePlotRow With {.VariableName = "X", .SmdBefore = 0.8, .SmdAfterMatching = 0.3, .SmdAfterWeighting = Double.NaN, .Threshold = 0.25},
            New PsmLovePlotRow With {.VariableName = "Nula", .SmdBefore = 0, .SmdAfterMatching = 0, .SmdAfterWeighting = Double.NaN, .Threshold = 0.25},
            New PsmLovePlotRow With {.VariableName = "Chýbajúca Ω", .SmdBefore = Double.NaN, .SmdAfterMatching = Double.NaN, .SmdAfterWeighting = Double.NaN, .Threshold = 0.25}}
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape()
        Dim spec As New PsmLoveChartSpec(New PsmLovePlotProjection(source))
        graphics.PsmLovePlotExcel.RenderPreparedChart(spec, 420, Function(height) shape)
        Dim series = shape.Chart.Collection.Items
        Assert.AreEqual(4, series.Count)
        CollectionAssert.AreEqual({0.3, 0.0}, DirectCast(series(1).XValues, Double()))
        CollectionAssert.AreEqual({1.0, 2.0}, DirectCast(series(1).Values, Double()))
        CollectionAssert.AreEqual({0.25, 0.25}, DirectCast(series(2).XValues, Double()))
        Assert.AreEqual(CInt(Microsoft.Office.Interop.Excel.XlMarkerStyle.xlMarkerStyleNone), series(3).MarkerStyle)
        CollectionAssert.AreEqual({"X", "Nula", "Chýbajúca Ω"}, series(3).Labels.Select(Function(point) point.DataLabel.Text).ToArray())
        Assert.IsTrue(shape.Chart.Legend.Entries(4).Deleted)
        Assert.IsTrue(shape.Chart.Y.ReversePlotOrder)
        Assert.AreEqual(shape.Chart.Y.MaximumScale, shape.Chart.Y.CrossesAt)
        Assert.AreEqual(CInt(InteropExcel.XlTickLabelPosition.xlTickLabelPositionLow), shape.Chart.X.TickLabelPosition)
        Assert.AreEqual(CInt(InteropExcel.XlTickMark.xlTickMarkOutside), shape.Chart.X.MajorTickMark)
    End Sub

    <DataTestMethod><DataRow(75,False)><DataRow(76,True)><DataRow(1,False)>
    Public Sub LoveMaximumWrappedLabelsEncloseFiniteRowsOrFailBeforeAllocation(count As Integer,tooTall As Boolean)
        Dim label=New String("Ω"c,240)
        Assert.AreEqual(240,label.Length)
        Dim rows=Enumerable.Range(0,count).Select(Function(index) New PsmLovePlotRow With {.VariableName=label,.SmdBefore=.3,.SmdAfterMatching=.04,.SmdAfterWeighting=.05,.Threshold=.2}).ToList()
        Dim projection As New PsmLovePlotProjection(rows),spec As New PsmLoveChartSpec(projection)
        Dim before=projection.BuildDataTable().Cast(Of Object)().ToArray(),creates=0,allocatedHeight=0.0
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        Dim create As Func(Of Double,Object)=Function(height)
            creates+=1 : allocatedHeight=height : shape.Height=CSng(height) : Return shape
        End Function
        If tooTall Then
            Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.PsmLovePlotExcel.RenderPreparedChart(spec,420,create))
            Assert.AreEqual(0,creates)
        Else
            graphics.PsmLovePlotExcel.RenderPreparedChart(spec,420,create)
            Assert.AreEqual(1,creates)
            Assert.IsTrue(allocatedHeight<=6000)
            Dim labels=shape.Chart.Collection.Items(2).Labels
            For Each point In labels
                Assert.IsTrue(point.DataLabel.Text.Split(ChrW(10)).All(Function(line) line.Length<=40))
                Dim raw=point.DataLabel.Text.Replace(vbLf,"")
                Assert.AreEqual(label,raw)
                Assert.AreEqual(240,raw.Length)
            Next
            Assert.AreEqual(Math.Max(420.0,140.0+count*78.0),allocatedHeight)
        End If
        CollectionAssert.AreEqual(before,projection.BuildDataTable().Cast(Of Object)().ToArray())
        CollectionAssert.AreEqual(Enumerable.Range(0,count).ToArray(),spec.SourceOrdinals)
        CollectionAssert.AreEqual(Enumerable.Repeat(.3,count).ToArray(),spec.Before)
    End Sub

    <DataTestMethod><DataRow("too-long")><DataRow("invalid-unicode")><DataRow("control")>
    Public Sub LoveInvalidDisplayLabelsKeepRawSourceAndAllocateNothing(kind As String)
        Dim label=If(kind="too-long",New String("Ω"c,241),If(kind="invalid-unicode",ChrW(&HD800).ToString(),"A" & ChrW(1) & "B"))
        Dim projection As New PsmLovePlotProjection(New List(Of PsmLovePlotRow) From {New PsmLovePlotRow With {.VariableName=label,.SmdBefore=.3,.Threshold=.2}})
        Dim before=projection.BuildDataTable().Cast(Of Object)().ToArray(),creates=0
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.PsmLovePlotExcel.RenderPreparedChart(New PsmLoveChartSpec(projection),420,Function(height)
            creates+=1 : Return New DunnettMcpFollowupTests.DunnettPlotShape
        End Function))
        Assert.AreEqual(0,creates)
        CollectionAssert.AreEqual(before,projection.BuildDataTable().Cast(Of Object)().ToArray())
    End Sub

    <TestMethod>
    Public Sub LoveSurrogatePairsWrapWithoutChangingRawLabelOrSplittingUnicode()
        Dim label=New String("Ω"c,240)
        Dim display=graphics.PsmLovePlotExcel.DisplayLabels({label})(0),parts=display.Split(ChrW(10))
        Assert.AreEqual(label,display.Replace(vbLf,""))
        Assert.IsTrue(parts.All(Function(line) line.Length<=40 AndAlso Not Char.IsHighSurrogate(line.Last()) AndAlso Not Char.IsLowSurrogate(line.First())))
        Assert.AreEqual(420.0,graphics.PsmLovePlotExcel.EnclosingHeight({label},420))
    End Sub

    <TestMethod>
    Public Sub StandardMcpAlternativeTextFaultDeletesOnlyItsOwnShape()
        Dim diagnostic="",data=DunnettMcp.Prepare(DunnettPlotTests.RetainedWorked(.01).Result,diagnostic)
        Dim existing As New DunnettMcpFollowupTests.DunnettPlotShape
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText=True}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned))
        Assert.AreEqual(1,owned.AlternativeTextWrites)
        Assert.AreEqual(1,owned.DeleteCount)
        Assert.AreEqual(0,existing.DeleteCount)
    End Sub

    <DataTestMethod><DataRow("alt")><DataRow("style")>
    Public Sub ActualMcpSemanticFailureRetainsPrimaryAndOwnedCleanupDiagnosticWithoutChangingResults(stage As String)
        Dim result=DunnettPlotTests.RetainedWorked(.01).Result,diagnostic=""
        Dim data=DunnettMcp.Prepare(result,diagnostic),labels=DirectCast(data.Labels.Clone(),String())
        Dim original=result.Comparisons.SelectMany(Function(row) New Double(){row.Difference,row.Lower,row.Upper}).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim plotBefore=New Double()(){data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray()
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText=stage="alt",.FailDelete=True}
        owned.Chart.Collection.FailMarker=stage="style"
        Dim prior As New DunnettMcpFollowupTests.DunnettPlotShape,creates=0
        Dim failure=Assert.ThrowsException(Of InvalidOperationException)(Sub() graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function()
            creates+=1 : Return owned
        End Function,description:=ComparisonChartPolicy.DescribeDunnett(result),pointMarkerStyles:=DunnettMcp.MarkerStyles(result)))
        Assert.AreEqual(If(stage="alt","injected alternative text fault","injected point marker fault"),failure.Message,"The actual semantic fault remains the primary exception, rather than a cleanup replacement or aggregate.")
        Assert.IsInstanceOfType(failure.Data("OwnedChartCleanupFailure"),GetType(InvalidOperationException))
        Dim cleanup=DirectCast(failure.Data("OwnedChartCleanupFailure"),Exception)
        Assert.AreEqual("injected owned delete fault",cleanup.Message)
        Assert.AreEqual(1,creates) : Assert.AreEqual(1,owned.DeleteCount) : Assert.AreEqual(0,prior.DeleteCount)
        Assert.IsFalse(owned.Deleted,"A failed native Delete is retained as incomplete cleanup, never recorded as success.")
        Assert.AreEqual(If(stage="alt",1,0),owned.AlternativeTextWrites)
        If stage="style" Then Assert.AreEqual(1,owned.Chart.Collection.Items(0).Labels(0).MarkerWrites)
        CollectionAssert.AreEqual(labels,data.Labels)
        CollectionAssert.AreEqual(plotBefore,New Double()(){data.Estimates,data.LowerLimits,data.UpperLimits}.SelectMany(Function(values) values).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        CollectionAssert.AreEqual(original,result.Comparisons.SelectMany(Function(row) New Double(){row.Difference,row.Lower,row.Upper}).Select(Function(value) BitConverter.DoubleToInt64Bits(value)).ToArray())
        Console.WriteLine("MCP_SEMANTIC_CLEANUP_FAILURE|" & stage & "|primary=" & failure.GetType().FullName & ":" & failure.Message & "|cleanup=" & cleanup.GetType().FullName & ":" & cleanup.Message & "|ownedDeleteAttempts=" & owned.DeleteCount & "|unrelatedDeleteAttempts=" & prior.DeleteCount)
    End Sub

    <TestMethod>
    Public Sub StandardMcpConsumesFullOriginalDescriptionIncludingDfAndControl()
        Dim result=DunnettPlotTests.RetainedWorked(.01).Result,diagnostic=""
        Dim data=DunnettMcp.Prepare(result,diagnostic),owned As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.MultipleComparisonPlotExcel.RenderMcp(data,10,20,560,Function() owned,description:=ComparisonChartPolicy.DescribeDunnett(result),pointMarkerStyles:=DunnettMcp.MarkerStyles(result))
        StringAssert.Contains(owned.AlternativeText,"pooled df = " & result.DegreesOfFreedom.ToString("R",Globalization.CultureInfo.InvariantCulture))
        StringAssert.Contains(owned.AlternativeText,result.Control.Id)
        StringAssert.Contains(owned.AlternativeText,"Non-rejection is not equivalence")
        Assert.AreEqual(1,owned.AlternativeTextWrites)
    End Sub

    <DataTestMethod><DataRow("Bias")><DataRow("Lower LoA")><DataRow("Upper LoA")><DataRow("Identity")><DataRow("Nonparametric Fit")>
    Public Sub NativeReferenceRolesAreVisibleWithoutColorAndAltSetterIsConsumed(role As String)
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        shape.Chart.Collection.NewSeries()
        Dim line As New AgreementPlotSeries(role,{-7.0,13.0},{2.5,2.5})
        AgreementPlotExcelCompatibility.AddReferenceSeries(shape.Chart,line,12345,1.5,False)
        Dim expected=If(role="Lower LoA","Lower limit of agreement",If(role="Upper LoA","Upper limit of agreement",If(role="Identity","Identity reference (y = x)",role)))
        AgreementPlotExcelCompatibility.ApplyReferenceSemantics(shape.Chart,2,{role},"Stored reference; no confidence band",Sub(value) shape.AlternativeText=value)
        Assert.IsTrue(shape.Chart.HasLegend)
        Assert.AreEqual(expected,shape.Chart.Collection.Items(1).Name)
        CollectionAssert.AreEqual(New Double(){-7,13},DirectCast(shape.Chart.Collection.Items(1).XValues,Double()))
        CollectionAssert.AreEqual(New Double(){2.5,2.5},DirectCast(shape.Chart.Collection.Items(1).Values,Double()))
        Assert.AreEqual("Stored reference; no confidence band",shape.AlternativeText)
    End Sub

    <TestMethod>
    Public Sub OwnedReferenceAnnotationFailureAndCleanupFailureStayTruthful()
        Dim existing As New DunnettMcpFollowupTests.DunnettPlotShape
        Dim owned As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText=True}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() owned,
            Sub(value) AgreementPlotExcelCompatibility.ApplyReferenceSemantics(value.Chart,2,Array.Empty(Of String)(),"reference description",Sub(text) value.AlternativeText=text),Sub(value) value.Delete()))
        Assert.AreEqual(1,owned.DeleteCount) : Assert.AreEqual(0,existing.DeleteCount)
        Dim failure=Assert.ThrowsException(Of AggregateException)(Sub() AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() owned,
            Sub(value) Throw New InvalidOperationException("annotation"),Sub(value) Throw New InvalidOperationException("cleanup")))
        Assert.AreEqual("annotation",failure.InnerExceptions(0).Message)
        Assert.AreEqual("cleanup",failure.InnerExceptions(1).Message)
    End Sub

    <TestMethod>
    Public Sub LoveActualRendererRetainsSortedRawChannelsAndNumericGuideline()
        Dim rows As New List(Of PsmLovePlotRow) From {
            New PsmLovePlotRow With {.VariableName="A Ω",.SmdBefore=.3,.SmdAfterMatching=.02,.SmdAfterWeighting=Double.NaN,.Threshold=.2,.Flag="unavailable weighting"},
            New PsmLovePlotRow With {.VariableName="B & <x>",.SmdBefore=-.1,.SmdAfterMatching=.4,.SmdAfterWeighting=-.05,.Threshold=.2,.Flag="imbalance"}}
        Dim projection As New PsmLovePlotProjection(rows),spec As New PsmLoveChartSpec(projection)
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape
        graphics.PsmLovePlotExcel.RenderProjectedChart(shape,spec)
        Assert.AreEqual(4,shape.Chart.Collection.Count)
        CollectionAssert.AreEqual(New Double(){.1,.3},DirectCast(shape.Chart.Collection.Items(0).XValues,Double()))
        CollectionAssert.AreEqual(New Double(){.4,.02},DirectCast(shape.Chart.Collection.Items(1).XValues,Double()))
        CollectionAssert.AreEqual(New Double(){.05,Double.NaN},DirectCast(shape.Chart.Collection.Items(2).XValues,Double()))
        CollectionAssert.AreEqual(New Integer(){8,2,1},shape.Chart.Collection.Items.Take(3).Select(Function(series) series.MarkerStyle).ToArray())
        Assert.AreEqual("Imbalance guideline |SMD| = 0.2",shape.Chart.Collection.Items(3).Name)
        Assert.IsTrue(shape.Chart.HasLegend)
        StringAssert.Contains(shape.AlternativeText,"not a statistical significance threshold")
        StringAssert.Contains(shape.AlternativeText,"unavailable values are not zero")
        Assert.AreEqual("B & <x>",shape.Chart.Collection.Items(2).Labels(0).DataLabel.Text)
        Assert.AreEqual("A Ω",shape.Chart.Collection.Items(2).Labels(1).DataLabel.Text)
        Assert.AreEqual(.2,spec.Threshold)
        Assert.AreEqual(.2,DirectCast(shape.Chart.Collection.Items(3).XValues,Double())(0))
    End Sub

    <DataTestMethod><DataRow(True)><DataRow(False)>
    Public Sub LoveAnnotationOrRoleLabelFaultUsesActualOwnedRollback(altFault As Boolean)
        Dim rows As New List(Of PsmLovePlotRow) From {New PsmLovePlotRow With {.VariableName="A",.SmdBefore=.3,.Threshold=.2}}
        Dim shape As New DunnettMcpFollowupTests.DunnettPlotShape With {.FailAlternativeText=altFault}
        shape.Chart.Collection.FailLabel=Not altFault
        shape.Chart.Collection.FailLabelsForAllSeries=Not altFault
        Assert.ThrowsException(Of InvalidOperationException)(Sub() AgreementPlotExcelCompatibility.RenderOwnedReferences(Function() shape,
            Sub(owned) graphics.PsmLovePlotExcel.RenderProjectedChart(owned,New PsmLoveChartSpec(New PsmLovePlotProjection(rows))),Sub(owned) owned.Delete()))
        Assert.AreEqual(1,shape.DeleteCount)
    End Sub
End Class
