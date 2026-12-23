Option Explicit On
Option Strict On
Imports BESHStatNG.Excel.Common
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core, BESHStatNG
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HistogramBoundaryAdapterTests
    Private Class HistogramRangeReader
        Inherits DunnettInputFollowupTests.GridReader
        Implements IColumnBounds
        Public Function BoundColumn(address As String) As String Implements IColumnBounds.BoundColumn
            Return MannWhitneyRangeReader.ResolveBound(address, Function(qualified)
                Finds.Add(qualified)
                Dim column = WindowsInputRanges.Columns(qualified)(0).StartColumn
                Return Cells.Keys.Where(Function(key) key.StartsWith(column & ":", StringComparison.Ordinal)).Select(Function(key) Integer.Parse(key.Split(":"c)(1))).DefaultIfEmpty(0).Max()
            End Function)
        End Function
    End Class
    Private Shared ReadOnly Sample As Double() = {0, 1, 2, 3, 4, 5, 6, 7}

    Private Shared Function Tokens(value As Object) As String
        If value Is Nothing Then Return "Nothing"
        Dim values = TryCast(value, Array)
        If values IsNot Nothing Then Return "[" & String.Join(",", values.Cast(Of Object)().Select(Function(item) Tokens(item))) & "]"
        Return value.GetType().Name & ":" & If(TypeOf value Is Double, BitConverter.DoubleToInt64Bits(CDbl(value)).ToString(CultureInfo.InvariantCulture), Convert.ToString(value, CultureInfo.InvariantCulture))
    End Function

    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub OrdinaryHostRawPreparationUsesOnePortablePartitionAndAuthoritativeWidth(rule As String)
        Dim values = DirectCast(Sample.Clone(), Double()), before = DirectCast(values.Clone(), Double())
        Dim histogram As New graphics.Histogram(values)
        histogram.compute(True, rule, True, False)
        Dim actual = histogram.PlotData(True), expected = HistogramPlotDataCore.Compute(values, True, rule, True, False)
        Assert.IsFalse(actual.PrettyBreaks)
        CollectionAssert.AreEqual(expected.ClassificationEdges, actual.ClassificationEdges)
        CollectionAssert.AreEqual(expected.Midpoints, actual.Midpoints)
        CollectionAssert.AreEqual(expected.Frequencies, actual.Frequencies)
        CollectionAssert.AreEqual(expected.NormalX, actual.NormalX)
        CollectionAssert.AreEqual(expected.NormalY, actual.NormalY)
        Assert.AreEqual(expected.BinWidth, actual.BinWidth)
        Assert.AreEqual(actual.ClassificationEdges.First(), actual.Axis.XMinimum)
        Assert.AreEqual(actual.ClassificationEdges.Last(), actual.Axis.XMaximum)
        Assert.AreEqual(values.Length, actual.Frequencies.Sum())
        Assert.IsFalse(histogram.PlotData(False).DrawBoxSummary)
        Assert.IsTrue(actual.DrawBoxSummary)
        CollectionAssert.AreEqual(before, values)
        If rule = "(Sturges)" Then
            CollectionAssert.AreEqual(New Double() {0, 1.75, 3.5, 5.25, 7}, actual.ClassificationEdges)
            CollectionAssert.AreEqual(New Double() {0.875, 2.625, 4.375, 6.125}, actual.Midpoints)
            CollectionAssert.AreEqual(New Integer() {2, 2, 2, 2}, actual.Frequencies)
        End If
        Capture("ordinary-raw-" & rule, {Tokens(actual.Bins), Tokens(actual.ClassificationEdges), Tokens(actual.BinWidth), Tokens(actual.NormalX), Tokens(actual.NormalY)})
    End Sub

    <DataTestMethod> <DataRow("(Sturges)")> <DataRow("(Doane)")> <DataRow("(Scott)")> <DataRow("(Freedman-Diaconis)")>
    Public Sub OmittedAndExplicitPrettyHostPreserveEveryLegacyPayloadValue(rule As String)
        For Each overlay In {False, True}
            For Each box In {False, True}
                Dim omitted As New graphics.Histogram(DirectCast(Sample.Clone(), Double())), explicitPretty As New graphics.Histogram(DirectCast(Sample.Clone(), Double()))
                omitted.compute(overlay, rule, box) : explicitPretty.compute(overlay, rule, box, True)
                Dim a = omitted.PlotData(box), b = explicitPretty.PlotData(box)
                Assert.AreEqual(Tokens(a.Bins), Tokens(b.Bins))
                Assert.AreEqual(Tokens(a.ClassificationEdges), Tokens(b.ClassificationEdges))
                Assert.AreEqual(Tokens(a.NormalX), Tokens(b.NormalX)) : Assert.AreEqual(Tokens(a.NormalY), Tokens(b.NormalY))
                Assert.AreEqual(Tokens(New Double() {a.Q1, a.Median, a.Q3, a.WhiskerLow, a.WhiskerHigh}), Tokens(New Double() {b.Q1, b.Median, b.Q3, b.WhiskerLow, b.WhiskerHigh}))
                Assert.AreEqual(a.Axis.XMinimum, b.Axis.XMinimum) : Assert.AreEqual(a.Axis.XMaximum, b.Axis.XMaximum)
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub NewFormSelectionsAreIndependentAndProductionPrepareReadsTheirOwnCheckbox()
        Using form As New UibyID(HelpTopic.Histogram)
            Assert.IsTrue(form.ckHistogramPrettyBreaks.Checked)
            Assert.IsTrue(form.ckCategoricalHistogramPrettyBreaks.Checked)
            form.ckHistogramPrettyBreaks.Checked = False
            Assert.IsTrue(form.ckCategoricalHistogramPrettyBreaks.Checked)
            form.optSturges.Checked = True
            Dim raw = form.PrepareHistogram(Sample).PlotData(True)
            Assert.IsFalse(raw.PrettyBreaks)
            CollectionAssert.AreEqual(New Double() {0, 1.75, 3.5, 5.25, 7}, raw.ClassificationEdges)
            form.ckHistogramPrettyBreaks.Checked = True
            Assert.IsTrue(form.PrepareHistogram(Sample).PlotData().PrettyBreaks)
        End Using
        Using form As New UibyID(HelpTopic.CategoricalHistogram)
            Assert.IsTrue(form.ckHistogramPrettyBreaks.Checked)
            Assert.IsTrue(form.ckCategoricalHistogramPrettyBreaks.Checked)
            form.ckCategoricalHistogramPrettyBreaks.Checked = False
            Assert.IsTrue(form.ckHistogramPrettyBreaks.Checked)
            Assert.IsFalse(form.CategoricalHistogramSelection().PrettyBreaks)
        End Using
        Assert.IsTrue(New CategoricalHistogramOptions().PrettyBreaks, "Dedicated form state does not change MW/default options.")
    End Sub

    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)>
    Public Sub AllCategoricalUiModesUsePooledRawBinsAndExistingRendererCommandArguments(mode As Integer)
        Using form As New UibyID(HelpTopic.CategoricalHistogram)
            form.ckCategoricalHistogramPrettyBreaks.Checked = False
            form.optCatHistSturges.Checked = True
            Select Case mode
                Case 0 : form.optCatHistBarsWithLegend.Checked = True
                Case 1 : form.optCatHistStackedBar.Checked = True
                Case 2 : form.optCatHistDifferentSampleSizes.Checked = True
                Case 3 : form.optCatHistComparativeHorizontal.Checked = True
                Case 4 : form.optCatHistComparativeVertical.Checked = True
            End Select
            Dim input As New UibyID.GroupedContinuousInputData With {.Values = Sample, .Groups = New Object() {"A", "B", "A", "B", "A", "B", "A", "B"}, .ContinuousName = "Reading", .GroupName = "Group"}
            Dim result = form.PrepareCategoricalHistogram(input)
            CollectionAssert.AreEqual(New Double() {0, 1.75, 3.5, 5.25, 7}, result.Edges)
            Assert.AreEqual(1.75R, result.BinWidth)
            Assert.IsFalse(result.Options.PrettyBreaks)
            For Each group In result.Series : CollectionAssert.AreEqual(New Double() {1, 1, 1, 1}, group.Counts) : Next
            Dim commands As New List(Of String), seriesIndex = 0
            CategoricalHistogramExcel.BindPreparedSeries(result, New CategoricalHistogramAppearance(), Sub(name, mids, values, chartType, fill, transparency, outline, weight)
                CollectionAssert.AreEqual(result.BinMidpoints, mids)
                Dim sign = If((mode = 3 AndAlso seriesIndex = 0) OrElse (mode = 4 AndAlso seriesIndex = 1), -1.0R, 1.0R)
                Dim expected = result.Series(seriesIndex).PlotValues.Select(Function(value) sign * value).ToArray()
                CollectionAssert.AreEqual(expected, values)
                Assert.AreEqual(If(mode = 1, 52, If(mode = 3, 57, 51)), chartType)
                commands.Add(name & ":" & Tokens(mids) & ":" & Tokens(values) & ":" & chartType)
                seriesIndex += 1
            End Sub)
            Assert.AreEqual(2, seriesIndex)
            Assert.IsTrue(result.Series.All(Function(group) group.PlotValues.All(Function(value) value >= 0)))
            Capture("categorical-mode-" & mode, commands)
        End Using
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualCategoricalFormAcquiresWholeAndBoundedLayoutsThroughBoundedSelectedColumnTransport(byId As Boolean)
        Dim captured As New List(Of String)
        For Each whole In {False, True}
            Dim reader As New HistogramRangeReader
            If byId Then
                reader.Put(1, 1, "Group") : reader.Put(1, 2, "Reading")
                For row = 0 To 7
                    reader.Put(row + 2, 1, If(row Mod 2 = 0, "A", "B"))
                    reader.Put(row + 2, 2, CDbl(row))
                Next
                reader.Put(10, 1, "A") : reader.Put(11, 2, 100.0R)
            Else
                reader.Put(1, 2, "0") : reader.Put(1, 3, "0")
                For row = 0 To 3
                    reader.Put(row + 2, 2, CDbl(row * 2)) : reader.Put(row + 2, 3, CDbl(row * 2 + 1))
                Next
            End If
            Using form As New UibyID(HelpTopic.CategoricalHistogram)
                form.GroupedRangeReader = reader
                form.optByID.Checked = byId : form.optByColumn.Checked = Not byId
                form.RefEdit1.InputWorksheetName = Function() "Sheet7"
                form.RefEdit2.InputWorksheetName = Function() "Sheet7"
                form.RefEdit1.Address = If(whole, "A:A", "A1:A11")
                form.RefEdit2.Address = If(byId, If(whole, "B:B", "B1:B11"), If(whole, "B:C", "B1:C5"))
                form.ckCategoricalHistogramPrettyBreaks.Checked = False
                form.optCatHistSturges.Checked = True
                Dim errorText As String = "", input = form.getGroupedContinuousData(errorText)
                Assert.AreEqual("", errorText)
                Assert.AreEqual(8, input.Values.Length)
                Assert.IsTrue(reader.MaxReadRows <= 11)
                If whole Then Assert.IsTrue(reader.Finds.Count > 0)
                If Not byId Then
                    CollectionAssert.AreEqual(New Object() {"0", "0", "0", "0", "0 (2)", "0 (2)", "0 (2)", "0 (2)"}, input.Groups)
                    CollectionAssert.AreEqual(New Double() {0, 2, 4, 6, 1, 3, 5, 7}, input.Values)
                End If
                Dim result = form.PrepareCategoricalHistogram(input)
                captured.Add(Tokens(input.Values) & Tokens(input.Groups) & Tokens(result.Edges) & String.Join(";", result.Series.Select(Function(group) Tokens(group.Counts))))
                Dim readsBefore = reader.Reads.Count
                form.RefEdit2.Address = "'[Other.xlsx]Sheet7'!B:B"
                Assert.IsNull(form.getGroupedContinuousData(errorText))
                Assert.AreEqual(readsBefore, reader.Reads.Count)
            End Using
        Next
        Assert.AreEqual(captured(0), captured(1))
        Capture("categorical-acquisition-" & byId, captured)
    End Sub

    <TestMethod>
    Public Sub ActualOrdinaryFormRawPreparationAgreesForWholeAndBoundedAcquisition()
        Dim captured As New List(Of String)
        For Each whole In {False, True}
            Dim reader As New DunnettInputFollowupTests.GridReader
            reader.Put(1, 2, "Reading")
            For row = 0 To 7 : reader.Put(row + 2, 2, CDbl(row)) : Next
            Using form As New UibyID(HelpTopic.Histogram)
                form.GroupedRangeReader = reader : form.optByColumn.Checked = True
                form.RefEdit2.InputWorksheetName = Function() "Sheet7"
                form.RefEdit2.Address = If(whole, "B:B", "B1:B9")
                form.ckHistogramPrettyBreaks.Checked = False : form.optSturges.Checked = True
                Dim errorText As String = "", data = form.getDataMultipleGroups(errorText)
                Assert.AreEqual("", errorText)
                Dim plot = form.PrepareHistogram(data.X(0)).PlotData(True)
                Assert.IsTrue(reader.MaxReadRows <= 9)
                captured.Add(Tokens(plot.ClassificationEdges) & Tokens(plot.Bins) & Tokens(plot.NormalY))
            End Using
        Next
        Assert.AreEqual(captured(0), captured(1))
        Capture("ordinary-acquisition", captured)
    End Sub

    <TestMethod>
    Public Sub CategoricalNativeColumnsRetainBothSparseEndsPastThePortableQuota()
        For Each whole In {False, True}
            Dim reader As New HistogramRangeReader
            reader.Put(1, 2, "B") : reader.Put(1, 3, "C")
            reader.Put(6000, 2, 1.0R) : reader.Put(6000, 3, 2.0R)
            Using form As New UibyID(HelpTopic.CategoricalHistogram)
                form.GroupedRangeReader = reader : form.optByColumn.Checked = True
                form.RefEdit2.InputWorksheetName = Function() "Sheet7"
                form.RefEdit2.Address = If(whole, "B:C", "B1:C6000")
                Dim errorText As String = ""
                Dim result = form.getGroupedContinuousData(errorText)
                Assert.AreEqual("", errorText)
                CollectionAssert.AreEqual({1.0R, 2.0R}, result.Values)
                Assert.AreEqual(2, reader.Reads.Count)
                Assert.AreEqual(6000, reader.MaxReadRows)
                Assert.AreEqual(If(whole, 2, 0), reader.Finds.Count)
            End Using
        Next
    End Sub

    Private Shared Sub Capture(name As String, lines As IEnumerable(Of String))
        Dim captureDirectory = Environment.GetEnvironmentVariable("BESH_INPUT_CHART_CAPTURE")
        If String.IsNullOrWhiteSpace(captureDirectory) Then Return
        Directory.CreateDirectory(captureDirectory)
        File.WriteAllLines(Path.Combine(captureDirectory, "histogram-" & name.Replace("/", "-") & ".txt"), lines)
    End Sub
End Class
