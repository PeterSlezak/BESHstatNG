Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Core.parametric
Imports System
Imports System.Linq
Imports System.Xml.Linq
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PairedRangeAcquisitionTests
    Private Shared Function MissingPairs() As DunnettInputFollowupTests.GridReader
        Dim reader As New DunnettInputFollowupTests.GridReader
        reader.Put(1, 3, "Before") : reader.Put(1, 7, "After")
        Dim first As Object() = {10.0, 20.0, Nothing, 40.0, 50.0, 60.0}
        Dim second As Object() = {7.0, Nothing, 32.0, 42.0, 45.0, 58.0}
        For i = 0 To first.Length - 1
            reader.Put(21 + i, 3, first(i)) : reader.Put(21 + i, 7, second(i))
        Next
        Return reader
    End Function

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub JoinedWholeAndBoundedInputsRetainActualMissingPairRows(swap As Boolean)
        Dim runs As New Collections.Generic.List(Of Double())
        For Each whole In {False, True}
            Dim reader = MissingPairs(), message = ""
            Dim first = If(whole, "'Sheet7'!$C:$C", "'Sheet7'!C1:C26")
            Dim second = If(whole, "'Sheet7'!$G:$G", "'Sheet7'!G1:G26")
            Dim admitted = WindowsPairedRangeReader.Acquire(If(swap, second, first), If(swap, first, second), reader.WorkbookName, reader, message)
            Assert.AreEqual("", message)
            Dim tested As New Global.BESHStatNG.Core.parametric.PairedTtest(admitted.X, {admitted.name1, admitted.name2})
            Dim result = tested.compute()
            Dim expected As Double() = If(swap, New Double() {-3, 2, -5, -2}, New Double() {3, -2, 5, 2})
            CollectionAssert.AreEqual(expected, tested.Differences)
            runs.Add(tested.Differences)
            Dim evidence = WindowsPairedInputAdapter.GetPairEvidence(admitted)
            CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, evidence.Pairs.Select(Function(p) p.First.WorksheetRow).ToArray())
            CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, evidence.Pairs.Select(Function(p) p.Second.WorksheetRow).ToArray())
            CollectionAssert.AreEqual(Enumerable.Repeat(If(swap, 7, 3), 4).ToArray(), evidence.Pairs.Select(Function(p) p.First.WorksheetColumn).ToArray())
            CollectionAssert.AreEqual(Enumerable.Repeat(If(swap, 3, 7), 4).ToArray(), evidence.Pairs.Select(Function(p) p.Second.WorksheetColumn).ToArray())
            Assert.AreEqual(If(swap, "After", "Before"), admitted.name1)
            Assert.AreEqual(If(swap, "Before", "After"), admitted.name2)
            Assert.IsTrue(reader.MaxReadRows <= 26)
            Assert.AreEqual(2, reader.Reads.Count)
            Assert.AreEqual(If(whole, 2, 0), reader.Finds.Count)
            DunnettInputFollowupTests.Capture("paired-input-" & swap & "-" & whole,
                New XElement("paired-input", New XAttribute("swap", swap), New XAttribute("whole-columns", whole),
                    New XAttribute("t", result.TestStatistics1), New XAttribute("p", result.Pvalue),
                    reader.Reads.Select(Function(address) New XElement("read", address)),
                    evidence.Pairs.Select(Function(pair, index) New XElement("pair",
                        New XAttribute("ordinal", index + 1), New XAttribute("row", pair.First.WorksheetRow),
                        New XAttribute("first-column", pair.First.WorksheetColumn), New XAttribute("second-column", pair.Second.WorksheetColumn),
                        New XAttribute("first", pair.First.Value), New XAttribute("second", pair.Second.Value),
                        New XAttribute("difference", tested.Differences(index))))))
            Dim copied = evidence.FirstValues
            copied(0) = 999 : admitted.X(0, 0) = 888
            Assert.AreEqual(If(swap, 7.0, 10.0), evidence.FirstValues(0))
        Next
        CollectionAssert.AreEqual(runs(0), runs(1))
    End Sub

    <TestMethod>
    Public Sub MismatchedPhysicalBoundsIntersectWithoutOrdinalPairing()
        Dim reader = MissingPairs(), message = ""
        Dim admitted = WindowsPairedRangeReader.Acquire("'Sheet7'!C21:C25", "'Sheet7'!G24:G26", reader.WorkbookName, reader, message)
        Assert.AreEqual("", message)
        CollectionAssert.AreEqual(New Double() {40, 42, 50, 45}, admitted.X.Cast(Of Double)().ToArray())
        CollectionAssert.AreEqual(New Integer() {24, 25}, WindowsPairedInputAdapter.GetPairEvidence(admitted).Pairs.Select(Function(p) p.First.WorksheetRow).ToArray())
    End Sub

    <TestMethod>
    Public Sub SourceOwnerAndSheetMismatchRejectBeforeValueRead()
        For Each secondAddress In {"'[Other.xlsx]Sheet7'!G1:G26", "'Other'!G1:G26", "'Sheet7'!G20:H26"}
            Dim reader = MissingPairs(), message = ""
            Assert.ThrowsException(Of ArgumentException)(Sub() WindowsPairedRangeReader.Acquire("'Sheet7'!C1:C26", secondAddress, reader.WorkbookName, reader, message))
            Assert.AreEqual(0, reader.Reads.Count)
        Next
        Dim ownReader = MissingPairs(), errorText = ""
        Assert.ThrowsException(Of ArgumentException)(Sub() WindowsPairedRangeReader.Acquire("'Sheet7'!C1:C26", "'Sheet7'!G1:G26", "Other.xlsx", ownReader, errorText))
        Assert.AreEqual(0, ownReader.Reads.Count)
    End Sub

    <TestMethod>
    Public Sub ExcessiveWholeColumnOccupiedExtentRejectsBeforePayloadRead()
        Dim reader = MissingPairs(), message = ""
        reader.Put(5001, 3, 1.0)
        Assert.ThrowsException(Of SpreadsheetInputValidationException)(Sub() WindowsPairedRangeReader.Acquire("'Sheet7'!C:C", "'Sheet7'!G:G", reader.WorkbookName, reader, message))
        Assert.AreEqual(0, reader.Reads.Count)
        Assert.AreEqual(2, reader.Finds.Count)
    End Sub

    <TestMethod>
    Public Sub SignedRankAndPairedTUseSameCompletePairsWithoutInputMutation()
        Dim reader = MissingPairs(), message = ""
        Dim admitted = WindowsPairedRangeReader.Acquire("'Sheet7'!C:C", "'Sheet7'!G:G", reader.WorkbookName, reader, message)
        Dim before = DirectCast(admitted.X.Clone(), Double(,))
        Dim expected As New Global.BESHStatNG.Core.nonparametric.WilcoxonTest(New Double(,) {{10, 7}, {40, 42}, {50, 45}, {60, 58}}, "Before", "After")
        Dim actual As New Global.BESHStatNG.Core.nonparametric.WilcoxonTest(admitted.X, admitted.name1, admitted.name2)
        CollectionAssert.AreEqual(expected.Differences, actual.Differences)
        Assert.AreEqual(expected.Compute().Pvalue, actual.Compute().Pvalue)
        CollectionAssert.AreEqual(before.Cast(Of Double)().ToArray(), admitted.X.Cast(Of Double)().ToArray())
        Assert.IsNull(WindowsPairedInputAdapter.GetPairEvidence(Nothing))
        Assert.IsNull(WindowsPairedInputAdapter.GetPairEvidence(New TwoGroupsPairedData))
    End Sub

    <DataTestMethod> <DataRow(False)> <DataRow(True)>
    Public Sub ActualFormUsesSelectedWorksheetAndOneJoinedAcquisition(signedRank As Boolean)
        For Each whole In {False, True}
            Dim reader = MissingPairs(), message = ""
            Using form As New UiTwoInputRefedits("Paired input", CInt(If(signedRank, HelpTopic.WilcoxonSignedRankTest, HelpTopic.PairedSingleSampleTTests)))
                form.PairedRangeReader = reader
                form.RefEdit1.InputWorksheetName55 = Function() "Sheet7"
                form.RefEdit2.InputWorksheetName55 = Function() "Sheet7"
                form.RefEdit1.txtAddress.Text = If(whole, "$C:$C", "C1:C26")
                form.RefEdit2.txtAddress.Text = If(whole, "$G:$G", "G1:G26")
                Assert.IsFalse(form.ckPairedDifferenceBoxPlot.Checked)
                Assert.AreEqual(Not signedRank, form.ckPairedDifferenceBoxPlot.Enabled)
                Dim admitted = form.getData(message)
                Assert.AreEqual("", message)
                Dim prepared = WindowsPairedTtest.Prepare(admitted, Not signedRank)
                CollectionAssert.AreEqual(New Double() {3, -2, 5, 2}, prepared.Differences)
                If Not signedRank Then
                    Assert.IsTrue(prepared.Plot.Available, prepared.Plot.Diagnostic)
                    CollectionAssert.AreEqual(New Integer() {21, 24, 25, 26}, prepared.Plot.SourceRows)
                End If
                Assert.AreEqual(2, reader.Reads.Count)
                Dim readCount = reader.Reads.Count
                form.RefEdit2.InputWorksheetName55 = Function() "Other"
                Assert.ThrowsException(Of ArgumentException)(Sub() form.getData(message))
                Assert.AreEqual(readCount, reader.Reads.Count)
            End Using
        Next
    End Sub
End Class
