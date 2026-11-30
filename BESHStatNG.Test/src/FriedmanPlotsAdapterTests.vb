Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Globalization
Imports System.Xml.Linq
Imports System.Windows.Forms
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.TestSupport
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class FriedmanPlotsAdapterTests
    Public Class FriedmanPlotStyleColor
        Public Property RGB As Integer
    End Class
    Public Class FriedmanPlotStyleFill
        Public Property Visible As Integer = -1
        Public Property ForeColor As New FriedmanPlotStyleColor
    End Class
    Public Class FriedmanPlotStyleLine
        Public Property Visible As Integer = -1
        Public Property ForeColor As New FriedmanPlotStyleColor
        Public Property Weight As Single
        Public Property DashStyle As Integer
    End Class
    Public Class FriedmanPlotStyleFont
        Public Property Name As String = ""
        Public Property Size As Double
        Public Property Bold As Integer
        Public Property Fill As New FriedmanPlotStyleFill
    End Class
    Public Class FriedmanPlotStyleRange
        Public Property Text As String = ""
        Public Property Font As New FriedmanPlotStyleFont
    End Class
    Public Class FriedmanPlotStyleFrame
        Public Property MarginLeft As Double = 1
        Public Property MarginRight As Double = 1
        Public Property MarginTop As Double = 1
        Public Property MarginBottom As Double = 1
        Public Property WordWrap As Integer = -1
        Public Property TextRange As New FriedmanPlotStyleRange
    End Class
    Public Class FriedmanPlotStyleShape
        Public Property Line As New FriedmanPlotStyleLine
        Public Property Fill As New FriedmanPlotStyleFill
        Public Property TextFrame2 As New FriedmanPlotStyleFrame
    End Class
    Private Shared Function AppliedAppearance(p As FriedmanPrimitive) As FriedmanPlotStyleShape
        Dim shape As New FriedmanPlotStyleShape
        FriedmanExcelSurface.ApplyPrimitiveAppearance(shape, p)
        If p.Kind = "text" Then
            Assert.AreEqual("Arial", shape.TextFrame2.TextRange.Font.Name)
            Assert.AreEqual(FriedmanPublicationStyle.FontSize(p.Role), shape.TextFrame2.TextRange.Font.Size)
            Assert.AreEqual(p.Text, shape.TextFrame2.TextRange.Text)
            Assert.AreEqual(0, shape.Line.Visible) : Assert.AreEqual(0, shape.Fill.Visible)
            Assert.AreEqual(0, shape.TextFrame2.WordWrap)
            Assert.AreEqual(FriedmanPublicationStyle.TextColor(p.Role), shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB)
        Else
            Assert.AreEqual(FriedmanPublicationStyle.Stroke(p.Role), shape.Line.ForeColor.RGB)
            Assert.AreEqual(CSng(p.Weight), shape.Line.Weight)
            Assert.AreEqual(If(p.Dashed, 4, 1), shape.Line.DashStyle)
            If p.Kind = "circle" OrElse p.Kind = "diamond" Then Assert.AreEqual(FriedmanPublicationStyle.Fill(p.Kind), shape.Fill.ForeColor.RGB)
        End If
        Return shape
    End Function
    Private Class Recorder
        Implements IFriedmanPlotSurface
        Public ReadOnly Roles As New List(Of String)
        Public ReadOnly Tops As New List(Of Double)
        Public ReadOnly Lefts As New List(Of Double)
        Public ReadOnly Heights As New List(Of Double)
        Public ReadOnly Scenes As New List(Of FriedmanPlotScene)
        Public ReadOnly Deleted As New List(Of String)
        Public FailDraw As Integer
        Public FailCreate As Integer
        Public Function Create(role As String, left As Double, top As Double, width As Double, height As Double, caption As String) As String Implements IFriedmanPlotSurface.Create
            If FailCreate = Roles.Count + 1 Then Throw New InvalidOperationException("create fault before ownership")
            Roles.Add(role) : Tops.Add(top) : Lefts.Add(left) : Heights.Add(height)
            Assert.IsTrue(width >= 720) : Assert.IsTrue(height > 0)
            Return "new-" & Roles.Count
        End Function
        Public Sub Draw(id As String, scene As FriedmanPlotScene) Implements IFriedmanPlotSurface.Draw
            Scenes.Add(scene)
            For Each p In scene.Primitives
                AppliedAppearance(p) ' Calls the actual Windows styling boundary on managed recording shapes.
            Next
            If Scenes.Count = FailDraw Then Throw New InvalidOperationException("draw fault")
        End Sub
        Public Function CreateBox(left As Double, top As Double, width As Double, height As Double) As String Implements IFriedmanPlotSurface.CreateBox
            Return Create("box", left, top, width, height, "box")
        End Function
        Public Sub Delete(id As String) Implements IFriedmanPlotSurface.Delete
            Assert.IsTrue(id.StartsWith("new-", StringComparison.Ordinal))
            Deleted.Add(id)
        End Sub
    End Class
    Private Class FriedmanPlotWriter
        Inherits ExcelDnaResultWriter
        Public ReadOnly Blocks As New List(Of ResultTableOutputBlock)
        Public Sub New()
            MyBase.New(21, 7)
        End Sub
        Friend Overrides Sub EnsureOutputWorksheet()
        End Sub
        Friend Overrides Sub WriteNativeOutputBlock(block As ResultTableOutputBlock, presentation As ResultTablePresentationIntent, numberFormat As String, alpha As Double?, autoFit As Boolean, Optional bounds As OutputRectangle = Nothing)
            Blocks.Add(block)
        End Sub
    End Class
    Private Shared Function Prepare(cd As Boolean, mean As Boolean, Optional key As String = "four", Optional alpha As Double = 0.05) As FriedmanPreparation
        Dim x = FriedmanInputMatrix(key)
        Dim data As New MultiGroupsPairedData With {.X = x, .varNames = CreateTreatmentNames(x.GetLength(1))}
        Return Ui0OneRefeditMulticol.CreateFriedmanPreparation(data, alpha, New FriedmanPlotOptions(cd, mean))
    End Function

    <DataTestMethod> <DataRow(False, False)> <DataRow(True, False)> <DataRow(False, True)> <DataRow(True, True)>
    Public Sub ActualGuiPreparationWriterAndRendererHonorEveryOptionMask(cd As Boolean, mean As Boolean)
        For Each desc In New Boolean() {False, True}
            For Each box In New Boolean() {False, True}
                For run = 1 To 2
                    Dim p = Prepare(cd, mean), tables As New List(Of ResultTable)(p.Tables)
                    If desc Then
                        Dim following As New ResultTable
                        following.SetBody(New Object(,) {{"descriptive following", 42.0}}) : tables.Add(following)
                    End If
                    If box Then
                        Dim actualBox = Ui0OneRefeditMulticol.PrepareFriedmanBox(New MultiGroupsPairedData With {.X = FriedmanInputMatrix("four"), .varNames = CreateTreatmentNames(4)})
                        tables.Add(actualBox.wrapResults())
                    End If
                    Dim writer As New FriedmanPlotWriter, sequence As New ProcessListofResultTables(tables)
                    sequence.writeToSheet(writer, True)
                    Assert.AreEqual(tables.Count, writer.Blocks.Count)
                    Assert.AreEqual(21, writer.Blocks(0).StartRow) : Assert.AreEqual(7, writer.Blocks(0).StartColumn)
                    For i = 0 To 5
                        CollectionAssert.AreEqual(Tokens(tables(i).returnSelf()), Tokens(p.Tables(i).returnSelf()))
                    Next
                    Dim recorder As New Recorder
                    Dim count = FriedmanPlotRenderer.Render(p, 314.0, (writer.RowID + 1) * 15.0, recorder, box)
                    Dim expected = If(cd, 1, 0) + If(mean, 1, 0)
                    Assert.AreEqual(If(expected = 0, 0, expected + If(box, 1, 0)), count)
                    For i = 0 To recorder.Tops.Count - 1
                        Assert.AreEqual(314.0, recorder.Lefts(i))
                        If i > 0 Then Assert.AreEqual(recorder.Tops(i - 1) + recorder.Heights(i - 1) + 24, recorder.Tops(i))
                    Next
                    For Each scene In recorder.Scenes
                        Assert.AreEqual(p.Plots.SourceIdentity, scene.SourceIdentity)
                        Assert.AreEqual(FriedmanPlotScene.Build(p.Plots, scene.MeanRankPlot).ToSvg(), scene.ToSvg())
                        Assert.AreEqual(4, scene.Primitives.Count(Function(v) v.Role = "treatment-label"))
                    Next
                    Assert.AreEqual(0, recorder.Deleted.Count)
                Next
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub FailureAndCancellationRemoveOnlyCurrentRunObjectsInReverseOrder()
        Dim p = Prepare(True, True)
        For fail = 1 To 2
            Dim r As New Recorder With {.FailDraw = fail}
            Assert.ThrowsException(Of InvalidOperationException)(Sub() FriedmanPlotRenderer.Render(p, 50, 900, r, True))
            CollectionAssert.AreEqual(Enumerable.Range(1, fail).Reverse().Select(Function(i) "new-" & i).ToArray(), r.Deleted.ToArray())
        Next
        Dim createFault As New Recorder With {.FailCreate = 3}
        Assert.ThrowsException(Of InvalidOperationException)(Sub() FriedmanPlotRenderer.Render(p, 50, 900, createFault, True))
        CollectionAssert.AreEqual(New String() {"new-2", "new-1"}, createFault.Deleted.ToArray())
        Dim cancelled As New Recorder, polls = 0
        Assert.ThrowsException(Of OperationCanceledException)(Sub() FriedmanPlotRenderer.Render(p, 50, 900, cancelled, True, Function()
                                                                                                                               polls += 1
                                                                                                                               Return polls = 3
                                                                                                                           End Function))
        CollectionAssert.AreEqual(New String() {"new-2", "new-1"}, cancelled.Deleted.ToArray())
    End Sub

    <TestMethod>
    Public Sub DeclineFailedWriteUnavailableAndBothOffCreateNothing()
        Dim r As New Recorder, p = Prepare(True, True)
        Assert.AreEqual(0, FriedmanPlotRenderer.Render(p, 0, 0, r, True, writeSucceeded:=False))
        Assert.AreEqual(0, FriedmanPlotRenderer.Render(p, 0, 0, r, True, overwriteAllowed:=False))
        Assert.AreEqual(0, FriedmanPlotRenderer.Render(Prepare(False, False), 0, 0, r, True))
        Assert.AreEqual(0, FriedmanPlotRenderer.Render(Prepare(True, True, "one"), 0, 0, r, True))
        Assert.AreEqual(0, r.Roles.Count)
        Assert.AreEqual(6, Prepare(True, True, "one").Tables.Length)
    End Sub

    <TestMethod>
    Public Sub ActualControlsAreIndependentUncheckedAndHiddenForOtherMethods()
        Using cd As New CheckBox, mean As New CheckBox
            Ui0OneRefeditMulticol.ConfigureFriedmanControls(cd, mean, True)
            Assert.IsTrue(cd.Visible AndAlso mean.Visible AndAlso cd.Enabled AndAlso mean.Enabled)
            Assert.IsFalse(cd.Checked OrElse mean.Checked)
            Assert.AreEqual("Critical-difference diagram", cd.Text) : Assert.AreEqual("Mean-rank plot", mean.Text)
            Assert.IsTrue(cd.Bottom <= mean.Top)
            cd.Checked = True : Assert.IsFalse(mean.Checked)
            Ui0OneRefeditMulticol.ConfigureFriedmanControls(cd, mean, False)
            Assert.IsFalse(cd.Visible OrElse mean.Visible OrElse cd.Enabled OrElse mean.Enabled OrElse cd.Checked OrElse mean.Checked)
        End Using
    End Sub

    <TestMethod>
    Public Sub ResizeStackUsesActualHeightsAndRetainsGapAtNonDefaultOrigin()
        CollectionAssert.AreEqual(New Double() {987, 1511, 2235}, FriedmanPlotRenderer.StackTops(987, {500, 700, 440}))
        CollectionAssert.AreEqual(New Double() {987, 1811, 2535}, FriedmanPlotRenderer.StackTops(987, {800, 700, 440}))
        Assert.ThrowsException(Of ArgumentOutOfRangeException)(Sub() FriedmanPlotRenderer.StackTops(0, {Double.NaN}))
    End Sub

    <TestMethod>
    Public Sub RecordingReceiptContainsActualSharedPrimitivesAtOutputOrigin()
        Dim p = Prepare(True, True), r As New Recorder
        FriedmanPlotRenderer.Render(p, 314, 987, r, True)
        Dim xml As New XElement("Friedman52-recording", New XAttribute("source", p.Plots.SourceIdentity))
        Assert.AreEqual(p.Inference.Alpha, p.Plots.Alpha)
        Assert.AreEqual(p.Inference.CriticalDifference, p.Plots.CD)
        Assert.AreEqual(p.Plots.CD.Value, CDbl(p.Tables(4).returnSelf()(11, 1)))
        xml.Add(New XAttribute("alpha", p.Plots.Alpha), New XAttribute("cd", p.Plots.CD.Value), New XAttribute("diagnostic", p.Inference.Diagnostic))
        For Each t In p.Inference.Treatments
            xml.Add(New XElement("treatment", New XAttribute("ordinal", t.Ordinal), New XAttribute("label", t.Label), New XAttribute("rank", t.MeanRank), New XAttribute("sum", t.SumRank)))
        Next
        For Each pair In p.Inference.Comparisons
            xml.Add(New XElement("pair", New XAttribute("first", pair.FirstTreatment.Ordinal), New XAttribute("second", pair.SecondTreatment.Ordinal), New XAttribute("reject", pair.Reject), New XAttribute("p", pair.AdjustedPValue)))
        Next
        For i = 0 To r.Roles.Count - 1
            Dim item As New XElement("container", New XAttribute("role", r.Roles(i)), New XAttribute("left", r.Lefts(i).ToString("R", CultureInfo.InvariantCulture)), New XAttribute("top", r.Tops(i).ToString("R", CultureInfo.InvariantCulture)), New XAttribute("height", r.Heights(i).ToString("R", CultureInfo.InvariantCulture)))
            If i < r.Scenes.Count Then
                For Each v In r.Scenes(i).Primitives
                    Dim appearance = AppliedAppearance(v)
                    item.Add(New XElement("primitive", New XAttribute("id", v.Id), New XAttribute("kind", v.Kind), New XAttribute("role", v.Role), New XAttribute("x", v.X), New XAttribute("y", v.Y), New XAttribute("x2", v.X2), New XAttribute("y2", v.Y2), New XAttribute("weight", v.Weight), New XAttribute("dashed", v.Dashed),
                        New XAttribute("font", appearance.TextFrame2.TextRange.Font.Name), New XAttribute("font-size", appearance.TextFrame2.TextRange.Font.Size), New XAttribute("font-bold", appearance.TextFrame2.TextRange.Font.Bold), New XAttribute("text-color", appearance.TextFrame2.TextRange.Font.Fill.ForeColor.RGB), New XAttribute("stroke", appearance.Line.ForeColor.RGB), New XAttribute("fill", appearance.Fill.ForeColor.RGB), v.Text))
                Next
            End If
            xml.Add(item)
        Next
        Assert.AreEqual(3, xml.Elements("container").Count())
        Dim folder = Environment.GetEnvironmentVariable("BESH_04A52_RECORD_DIR")
        If Not String.IsNullOrEmpty(folder) Then xml.Save(IO.Path.Combine(folder, "windows-recording.xml"))
    End Sub

    <DataTestMethod>
    <DataRow("worked", 0.05)> <DataRow("missing", 0.05)> <DataRow("identical", 0.05)>
    <DataRow("equal", 0.05)> <DataRow("mixed", 0.05)> <DataRow("mixed", 0.01)>
    Public Sub ActualRecordingRetainsTiedMissingAndAlphaDependentSource(key As String, alpha As Double)
        Dim p = Prepare(True, True, key, alpha), r As New Recorder
        Assert.AreEqual(2, FriedmanPlotRenderer.Render(p, 122, 777, r, False))
        Assert.AreEqual(alpha, p.Plots.Alpha)
        For Each scene In r.Scenes
            Assert.AreEqual(p.Plots.SourceIdentity, scene.SourceIdentity)
            Assert.AreEqual(p.Inference.CriticalDifference, scene.SourceSpec.CD)
            For Each point In scene.SourceSpec.Points
                Assert.AreEqual(p.Inference.Treatments.Single(Function(t) t.Ordinal = point.Ordinal).MeanRank, point.MeanRank)
            Next
            Assert.AreEqual(p.Inference.TreatmentCount, scene.Primitives.Count(Function(v) v.Role = "treatment-marker"))
        Next
        If key = "mixed" Then
            Assert.AreEqual(If(alpha = 0.01, 2, 3), p.Plots.Groups.Length)
            Assert.AreEqual(If(alpha = 0.01, 3, 2), p.Plots.Groups(0).Members.Length)
        End If
    End Sub

    <TestMethod>
    Public Sub PublicationAppearanceUsesActualWindowsBoundaryWithoutOffice()
        Dim title = AppliedAppearance(New FriedmanPrimitive("title", "text", "title", 0, 0, 100, 26, "Mean ranks"))
        Assert.AreEqual(18.0, title.TextFrame2.TextRange.Font.Size) : Assert.AreEqual(-1, title.TextFrame2.TextRange.Font.Bold)
        Dim dot = AppliedAppearance(New FriedmanPrimitive("marker-1", "circle", "treatment-marker", 40, 100, 40, 100, weight:=2))
        Assert.AreEqual(&H242424, dot.Fill.ForeColor.RGB)
        Dim span = AppliedAppearance(New FriedmanPrimitive("span-1", "line", "visual-cd-span", 40, 100, 90, 100, weight:=2))
        Assert.AreEqual(&H888888, span.Line.ForeColor.RGB)
        Dim grid = AppliedAppearance(New FriedmanPrimitive("grid-1", "line", "rank-grid", 40, 100, 40, 200, weight:=0.5))
        Assert.AreEqual(&HE4E4E4, grid.Line.ForeColor.RGB)
    End Sub
End Class
