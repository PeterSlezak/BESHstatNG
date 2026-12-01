Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Windows.Forms
Imports BESHStatNG
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class HeaderDiscoveryAcquisitionTests
    Private Shared Sub OnSta(body As System.Action)
        Dim failure As Exception = Nothing
        Dim worker As New Thread(Sub()
                                     Try
                                         Assert.IsNull(AppGlobals.app, "Header discovery fixtures never attach Excel.")
                                         body()
                                     Catch ex As Exception
                                         failure = ex
                                     End Try
                                 End Sub)
        worker.IsBackground = True
        worker.SetApartmentState(ApartmentState.STA)
        worker.Start()
        Assert.IsTrue(worker.Join(30000), "Managed header discovery exceeded its deadline.")
        If failure IsNot Nothing Then Throw failure
    End Sub

    <DataTestMethod><DataRow("en-US", True)><DataRow("en-US", False)>
    <DataRow("sk-SK", True)><DataRow("sk-SK", False)>
    Public Sub ActualDiscoveryPreservesHeaderKindsCultureAndCountVersusCountA(culture As String, numericOnly As Boolean)
        OnSta(Sub()
                  Dim saved = CultureInfo.CurrentCulture
                  Try
                      CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
                      Dim raw As Object() = {"text header", Nothing, ExcelEmpty.Value, ExcelMissing.Value,
                          ExcelError.ExcelErrorDiv0, ExcelError.ExcelErrorNA, 7.5, True, New DateTime(2026, 1, 2),
                          "0", "", "   ", "only text", "IsNA sentinel", False, ""}
                      Dim numericCounts = {3, 2, 1, 1, 1, 1, 2, 1, 1, 4, 1, 0, 0, 1, 0, 0}
                      Dim allCounts = {4, 2, 1, 1, 2, 2, 2, 2, 2, 5, 2, 1, 3, 1, 1, 1}
                      Dim reads As New List(Of Integer), isNaQueries As New List(Of Integer), countQueries As New List(Of Integer)
                      Using list As New ListBox()
                          list.Items.Add("owner-existing-item")
                          Dim actual = UIprocedures.DiscoverVariableHeaders(1, raw.Length, 16384, 100, 1048576, list, numericOnly,
                              Function(column)
                                  isNaQueries.Add(column)
                                  Return column = 6 OrElse column = 14
                              End Function,
                              Function(column)
                                  reads.Add(column)
                                  Return raw(column - 1)
                              End Function,
                              Function(column, maximumRows, onlyNumbers)
                                  Assert.AreEqual(100, maximumRows) : Assert.AreEqual(numericOnly, onlyNumbers)
                                  countQueries.Add(column)
                                  Return If(onlyNumbers, numericCounts(column - 1), allCounts(column - 1))
                              End Function)
                          Dim expectedColumns = If(numericOnly, {1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 14}, Enumerable.Range(1, 16).ToArray())
                          CollectionAssert.AreEqual(Enumerable.Range(1, 16).ToArray(), reads)
                          CollectionAssert.AreEqual(reads, isNaQueries) : CollectionAssert.AreEqual(reads, countQueries)
                          Assert.AreEqual(expectedColumns.Length, actual.Count)
                          Assert.AreEqual(expectedColumns.Length + 1, list.Items.Count)
                          Assert.AreEqual("owner-existing-item", list.Items(0))
                          Dim expectedHeaders As String() = {"text header", "VarB", "VarC", "VarD", "VarE", "VarF",
                              If(culture = "sk-SK", "7,5", "7.5"), "True", If(culture = "sk-SK", "2. 1. 2026", "1/2/2026"),
                              "0", "", "   ", "only text", "VarN", "False", ""}
                          For index = 0 To expectedColumns.Length - 1
                              Dim column = expectedColumns(index), letter = SpreadsheetRangeAddress.ColumnLetters(column)
                              Dim hasHeader = Not ({2, 3, 4, 5, 6, 14}).Contains(column)
                              Dim expectedHeader = expectedHeaders(column - 1)
                              Dim expectedDisplay = If(hasHeader, expectedHeader & " | Var" & letter, expectedHeader)
                              Dim info = actual(expectedDisplay)
                              Assert.AreEqual(column, info.ColumnNumber) : Assert.AreEqual(letter, info.ColumnLetter)
                              Assert.AreEqual(expectedHeader, info.HeaderText) : Assert.AreEqual(hasHeader, info.HasHeader)
                              Assert.AreEqual(expectedDisplay, info.DisplayText)
                              Assert.AreEqual(index, info.ListBoxIndex, "Retain the original returned-dictionary index convention, even when appending.")
                              Assert.AreEqual(expectedDisplay, list.Items(index + 1))
                          Next
                      End Using
                  Finally
                      CultureInfo.CurrentCulture = saved
                  End Try
              End Sub)
    End Sub

    <DataTestMethod><DataRow("IsNA COM")><DataRow("header COM")><DataRow("count COM")>
    <DataRow("source changed")><DataRow("cancel after metadata")>
    Public Sub DiscoveryFaultsAndCancellationLeaveExistingListUntouched(kind As String)
        OnSta(Sub()
                  Dim headerReads As Integer, counts As Integer, naQueries As Integer
                  Dim changed As Boolean, cancelled As Boolean
                  Using list As New ListBox()
                      list.Items.Add("owner-item")
                      Dim invoke As System.Action =
                          Sub()
                              UIprocedures.DiscoverVariableHeaders(1, 2, 256, 20, 65536, list, True,
                                  Function(column)
                                      naQueries += 1
                                      If column = 2 AndAlso kind = "IsNA COM" Then Throw New COMException("synthetic selected IsNA query unavailable")
                                      Return False
                                  End Function,
                                  Function(column)
                                      headerReads += 1
                                      If column = 2 AndAlso kind = "header COM" Then Throw New COMException("synthetic selected header unavailable")
                                      If column = 2 AndAlso kind = "source changed" Then changed = True
                                      Return "header" & column.ToString(CultureInfo.InvariantCulture)
                                  End Function,
                                  Function(column, rows, numeric)
                                      counts += 1
                                      If column = 2 AndAlso kind = "count COM" Then Throw New COMException("synthetic selected count unavailable")
                                      If column = 2 AndAlso kind = "cancel after metadata" Then cancelled = True
                                      Return 2
                                  End Function,
                                  Sub()
                                      If changed Then Throw New ArgumentException("The selected source changed.")
                                      If cancelled Then Throw New OperationCanceledException("Synthetic preview cancelled.")
                                  End Sub)
                          End Sub
                      If kind = "cancel after metadata" Then
                          Assert.ThrowsException(Of OperationCanceledException)(invoke)
                      Else
                          Dim errorValue = Assert.ThrowsException(Of ArgumentException)(invoke)
                          If kind.EndsWith("COM", StringComparison.Ordinal) Then Assert.IsInstanceOfType(errorValue.InnerException, GetType(COMException))
                      End If
                      Assert.AreEqual(1, list.Items.Count) : Assert.AreEqual("owner-item", list.Items(0))
                      Assert.AreEqual(2, naQueries)
                      Assert.AreEqual(If(kind = "IsNA COM", 1, 2), headerReads)
                      Assert.AreEqual(If(kind = "IsNA COM" OrElse kind = "header COM" OrElse kind = "source changed", 1, 2), counts)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub CancellationBeforeDiscoveryMakesNoHeaderOrMetadataRequests()
        OnSta(Sub()
                  Dim calls As Integer
                  Using list As New ListBox()
                      Assert.ThrowsException(Of OperationCanceledException)(
                          Sub()
                              UIprocedures.DiscoverVariableHeaders(1, 3, 256, 65536, 65536, list, True,
                                  Function(column)
                                      calls += 1 : Return False
                                  End Function,
                                  Function(column)
                                      calls += 1 : Return "header"
                                  End Function,
                                  Function(column, rows, numeric)
                                      calls += 1 : Return 1
                                  End Function,
                                  Sub() Throw New OperationCanceledException("Synthetic preview cancelled before metadata."))
                          End Sub)
                      Assert.AreEqual(0, calls) : Assert.AreEqual(0, list.Items.Count)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub DiscoveryUsesCapturedOwnerSentinelsWhenAnotherSameNamedSheetBecomesActive()
        OnSta(Sub()
                  Dim selectedOwner As New Object(), otherOwner As New Object(), currentSource As Object = selectedOwner, activeOwner As Object = selectedOwner
                  Dim selectedHeaders = New String() {"Selected book first", "Selected book second"}
                  Dim wrongHeaders = New String() {"Wrong book first", "Wrong book second"}
                  Dim reads As Integer, counts As Integer
                  Using list As New ListBox()
                      Dim actual = UIprocedures.DiscoverVariableHeaders(2, 2, 256, 65536, 65536, list, False,
                          Function(column) False,
                          Function(column)
                              reads += 1
                              activeOwner = otherOwner
                              Return If(Object.ReferenceEquals(currentSource, selectedOwner), selectedHeaders(column - 2), wrongHeaders(column - 2))
                          End Function,
                          Function(column, rows, numeric)
                              counts += 1
                              Assert.AreEqual(65536, rows) : Assert.IsFalse(numeric)
                              Return 2
                          End Function,
                          Sub()
                              If Not Object.ReferenceEquals(currentSource, selectedOwner) Then Throw New ArgumentException("Selected book closed or changed.")
                          End Sub)
                      Assert.AreSame(otherOwner, activeOwner)
                      CollectionAssert.AreEqual({"Selected book first | VarB", "Selected book second | VarC"}, list.Items.Cast(Of Object)().Select(Function(value) CStr(value)).ToArray())
                      Assert.AreEqual(2, actual.Count) : Assert.AreEqual(2, reads) : Assert.AreEqual(2, counts)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(0, 1, 256, 10, 65536)><DataRow(1, 0, 256, 10, 65536)>
    <DataRow(256, 2, 256, 10, 65536)><DataRow(2147483647, 2147483647, 16384, 10, 1048576)>
    <DataRow(1, 1, 0, 10, 65536)><DataRow(1, 1, 16385, 10, 1048576)>
    <DataRow(1, 1, 256, 0, 65536)><DataRow(1, 1, 256, 65537, 65536)>
    <DataRow(1, 1, 256, 10, 0)><DataRow(1, 1, 16384, 10, 1048577)>
    Public Sub InvalidPreviewDimensionsRejectBeforeScalarOrMetadataRead(first As Integer, count As Integer, columns As Integer, maximumRows As Integer, worksheetRows As Integer)
        OnSta(Sub()
                  Dim calls As Integer
                  Using list As New ListBox()
                      Assert.ThrowsException(Of ArgumentException)(
                          Sub()
                              UIprocedures.DiscoverVariableHeaders(first, count, columns, maximumRows, worksheetRows, list, True,
                                  Function(column)
                                      calls += 1 : Return False
                                  End Function,
                                  Function(column)
                                      calls += 1 : Return "header"
                                  End Function,
                                  Function(column, rows, numeric)
                                      calls += 1 : Return 1
                                  End Function)
                          End Sub)
                      Assert.AreEqual(0, calls) : Assert.AreEqual(0, list.Items.Count)
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(256, 65536, "IV")><DataRow(16384, 1048576, "XFD")>
    Public Sub LastPermittedHeaderColumnHasOneScalarReadAndOneMetadataCount(column As Integer, rows As Integer, letter As String)
        OnSta(Sub()
                  Dim reads As Integer, counts As Integer
                  Using list As New ListBox()
                      Dim actual = UIprocedures.DiscoverVariableHeaders(column, 1, column, rows, rows, list, True,
                          Function(selected) False,
                          Function(selected)
                              reads += 1 : Assert.AreEqual(column, selected) : Return Nothing
                          End Function,
                          Function(selected, maximumRows, numeric)
                              counts += 1 : Assert.AreEqual(column, selected) : Assert.AreEqual(rows, maximumRows) : Return 1
                          End Function)
                      Dim info = actual("Var" & letter)
                      Assert.IsFalse(info.HasHeader) : Assert.AreEqual(letter, info.ColumnLetter)
                      Assert.AreEqual(1, reads) : Assert.AreEqual(1, counts)
                  End Using
              End Sub)
    End Sub

    <TestMethod>
    Public Sub FullHeaderRowKeepsEstablishedPerCellReadsWithoutInventedAggregateQuota()
        OnSta(Sub()
                  Dim reads As Integer, metadata As Integer
                  Using list As New ListBox()
                      Dim actual = UIprocedures.DiscoverVariableHeaders(1, 16384, 16384, 1048576, 1048576, list, True,
                          Function(column) False,
                          Function(column)
                              reads += 1 : Return "header"
                          End Function,
                          Function(column, rows, numeric)
                              metadata += 1 : Return 1
                          End Function)
                      Assert.AreEqual(16384, reads) : Assert.AreEqual(16384, metadata)
                      Assert.AreEqual(16384, actual.Count) : Assert.AreEqual(16384, list.Items.Count)
                      Assert.AreEqual("header | VarA", list.Items(0))
                      Assert.AreEqual("header | VarXFD", list.Items(16383))
                  End Using
              End Sub)
    End Sub

    <DataTestMethod><DataRow(-1)><DataRow(11)>
    Public Sub UnverifiableMetadataCountCannotPublishPartiallyPreparedHeaderList(count As Integer)
        OnSta(Sub()
                  Using list As New ListBox()
                      list.Items.Add("owner-item")
                      Assert.ThrowsException(Of ArgumentException)(
                          Sub()
                              UIprocedures.DiscoverVariableHeaders(1, 2, 256, 10, 65536, list, True,
                                  Function(column) False, Function(column) "header",
                                  Function(column, rows, numeric) If(column = 1, 1, count))
                          End Sub)
                      Assert.AreEqual(1, list.Items.Count) : Assert.AreEqual("owner-item", list.Items(0))
                  End Using
              End Sub)
    End Sub
End Class
