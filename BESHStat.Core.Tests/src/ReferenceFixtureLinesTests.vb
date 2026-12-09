Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class ReferenceFixtureLinesTests
    Private Shared Function TemporaryDirectory() As String
        Dim folder As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "reference-fixture-lines", Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(folder)
        Return folder
    End Function

    Private Shared Function WriteInput(bytes As Byte()) As String
        Dim path As String = System.IO.Path.Combine(TemporaryDirectory(), "input.tsv")
        File.WriteAllBytes(path, bytes)
        Return path
    End Function

    Private Shared Function Encoded(text As String, encoding As Encoding) As Byte()
        Return encoding.GetPreamble().Concat(encoding.GetBytes(text)).ToArray()
    End Function

    Private Shared Sub SameFrameworkLine(path As String, index As Integer, label As String)
        Dim expected As String
        Try
            expected = File.ReadLines(path).Skip(index).First()
        Catch expectedError As InvalidOperationException
            Dim actualError = Assert.ThrowsException(Of InvalidOperationException)(Sub() ReferenceFixtureLines.ReadLine(path, index), label)
            Assert.AreEqual(expectedError.Message, actualError.Message, label)
            Return
        Catch expectedError As DecoderFallbackException
            Dim actualError = Assert.ThrowsException(Of DecoderFallbackException)(Sub() ReferenceFixtureLines.ReadLine(path, index), label)
            Assert.AreEqual(expectedError.Message, actualError.Message, label)
            Return
        End Try
        Assert.AreEqual(expected, ReferenceFixtureLines.ReadLine(path, index), label)
    End Sub

    <DataTestMethod>
    <DataRow("ascii-lf")> <DataRow("ascii-crlf")> <DataRow("ascii-cr")>
    <DataRow("mixed-endings")> <DataRow("utf8-bom")> <DataRow("utf8-unicode")>
    <DataRow("utf16-le")> <DataRow("utf16-be")> <DataRow("utf32-le")> <DataRow("utf32-be")>
    <DataRow("invalid-utf8-prefix")> <DataRow("invalid-utf8-selected")>
    Public Sub ReadLineRetainsFrameworkEncodingAndTerminatorSemantics(kind As String)
        Dim text As String = "first" & vbLf & vbLf & "selected" & vbLf & "last"
        Dim bytes As Byte()
        Select Case kind
            Case "ascii-lf" : bytes = New UTF8Encoding(False).GetBytes(text)
            Case "ascii-crlf" : bytes = New UTF8Encoding(False).GetBytes(text.Replace(vbLf, vbCrLf))
            Case "ascii-cr" : bytes = New UTF8Encoding(False).GetBytes(text.Replace(vbLf, vbCr))
            Case "mixed-endings" : bytes = New UTF8Encoding(False).GetBytes("first" & vbCr & vbLf & "selected" & vbCrLf & "last")
            Case "utf8-bom" : bytes = Encoded(text, New UTF8Encoding(True))
            Case "utf8-unicode" : bytes = New UTF8Encoding(False).GetBytes("Žltý" & vbLf & "ASCII" & vbLf & "秘密" & Char.ConvertFromUtf32(&H1F512) & vbLf & "last")
            Case "utf16-le" : bytes = Encoded(text, New UnicodeEncoding(False, True))
            Case "utf16-be" : bytes = Encoded(text, New UnicodeEncoding(True, True))
            Case "utf32-le" : bytes = Encoded(text, New UTF32Encoding(False, True))
            Case "utf32-be" : bytes = Encoded(text, New UTF32Encoding(True, True))
            Case "invalid-utf8-prefix"
                bytes = New Byte() {&HC3, &H28, 10}.Concat(New UTF8Encoding(False).GetBytes("ASCII" & vbLf & "last")).ToArray()
            Case "invalid-utf8-selected"
                bytes = New UTF8Encoding(False).GetBytes("first" & vbLf).Concat(New Byte() {&HFF, 10}).Concat(New UTF8Encoding(False).GetBytes("last")).ToArray()
            Case Else : Assert.Fail(kind) : Return
        End Select
        Dim path As String = WriteInput(bytes)
        For index As Integer = -3 To 6
            SameFrameworkLine(path, index, kind & " row " & index.ToString())
        Next
        CollectionAssert.AreEqual(bytes, File.ReadAllBytes(path), "Reads never modify the fixture bytes.")
    End Sub

    <DataTestMethod>
    <DataRow("empty")> <DataRow("blank-first")> <DataRow("only-newline")>
    <DataRow("final-no-newline")> <DataRow("final-newline")> <DataRow("large-prefix")>
    <DataRow("large-selected")> <DataRow("unicode-selected-after-large-ascii")>
    <DataRow("terminator-boundary")> <DataRow("crlf-boundary")>
    <DataRow("unicode-prefix-before-ascii")> <DataRow("invalid-prefix-before-ascii")>
    Public Sub SelectedRowsRetainEmptyFinalAndCrossBufferBoundaries(kind As String)
        Dim text As String
        Select Case kind
            Case "empty" : text = String.Empty
            Case "blank-first" : text = vbLf & "second" & vbLf
            Case "only-newline" : text = vbLf
            Case "final-no-newline" : text = "first" & vbLf & "last"
            Case "final-newline" : text = "first" & vbLf & "last" & vbLf
            Case "large-prefix" : text = New String("x"c, 196603) & vbLf & "selected" & vbLf & "last"
            Case "large-selected" : text = "first" & vbLf & New String("y"c, 196603) & vbLf & "last"
            Case "unicode-selected-after-large-ascii" : text = "first" & vbLf & New String("y"c, 196603) & "Ω" & vbLf & "last"
            Case "terminator-boundary" : text = New String("x"c, 65535) & vbLf & "selected" & vbLf
            Case "crlf-boundary" : text = New String("x"c, 65535) & vbCrLf & "selected" & vbLf
            Case "unicode-prefix-before-ascii" : text = New String("x"c, 65535) & "Ω" & vbLf & "selected" & vbLf
            Case "invalid-prefix-before-ascii" : text = String.Empty
            Case Else : Assert.Fail(kind) : Return
        End Select
        Dim bytes As Byte() = If(kind = "invalid-prefix-before-ascii",
            New UTF8Encoding(False).GetBytes(New String("x"c, 65535)).Concat(New Byte() {&HFF, 10}).Concat(New UTF8Encoding(False).GetBytes("selected" & vbLf & "last")).ToArray(),
            New UTF8Encoding(False).GetBytes(text))
        Dim path As String = WriteInput(bytes)
        For index As Integer = -1 To 4
            SameFrameworkLine(path, index, kind & " row " & index.ToString())
        Next
        CollectionAssert.AreEqual(bytes, File.ReadAllBytes(path))
    End Sub

    <TestMethod>
    Public Sub MissingInvalidAndLockedPathsKeepPreciseFrameworkErrors()
        Dim missing As String = System.IO.Path.Combine(TemporaryDirectory(), "missing.tsv")
        Dim expectedMissing = Assert.ThrowsException(Of FileNotFoundException)(Sub() File.ReadLines(missing).First())
        Dim actualMissing = Assert.ThrowsException(Of FileNotFoundException)(Sub() ReferenceFixtureLines.ReadLine(missing, 0))
        Assert.AreEqual(expectedMissing.Message, actualMissing.Message)
        Assert.AreEqual(expectedMissing.FileName, actualMissing.FileName)
        Dim expectedNull = Assert.ThrowsException(Of ArgumentNullException)(Sub() File.ReadLines(Nothing).First())
        Dim actualNull = Assert.ThrowsException(Of ArgumentNullException)(Sub() ReferenceFixtureLines.ReadLine(Nothing, 0))
        Assert.AreEqual(expectedNull.ParamName, actualNull.ParamName)
        Assert.AreEqual(expectedNull.Message, actualNull.Message)
        Dim expectedEmpty = Assert.ThrowsException(Of ArgumentException)(Sub() File.ReadLines(String.Empty).First())
        Dim actualEmpty = Assert.ThrowsException(Of ArgumentException)(Sub() ReferenceFixtureLines.ReadLine(String.Empty, 0))
        Assert.AreEqual(expectedEmpty.ParamName, actualEmpty.ParamName)
        Assert.AreEqual(expectedEmpty.Message, actualEmpty.Message)
        Dim path As String = WriteInput(New UTF8Encoding(False).GetBytes("first" & vbLf))
        Using exclusive As New FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
            Dim expectedLock = Assert.ThrowsException(Of IOException)(Sub() File.ReadLines(path).First())
            Dim actualLock = Assert.ThrowsException(Of IOException)(Sub() ReferenceFixtureLines.ReadLine(path, 0))
            Assert.AreEqual(expectedLock.HResult, actualLock.HResult)
            Assert.AreEqual(expectedLock.Message, actualLock.Message)
        End Using
    End Sub

    <TestMethod>
    Public Sub FreshReadsAndDetachedSplitArraysDoNotShareMutableState()
        Dim path As String = WriteInput(New UTF8Encoding(False).GetBytes("id0" & vbTab & "a" & vbLf & "id1" & vbTab & "b"))
        Dim first As String() = ReferenceFixtureLines.ReadLine(path, 0).Split(ChrW(9))
        first(0) = "mutated"
        CollectionAssert.AreEqual(New String() {"id0", "a"}, ReferenceFixtureLines.ReadLine(path, 0).Split(ChrW(9)))
        File.WriteAllText(path, "changed" & vbTab & "fresh" & vbLf, New UTF8Encoding(False))
        Assert.AreEqual("changed" & vbTab & "fresh", ReferenceFixtureLines.ReadLine(path, 0))
        SameFrameworkLine(path, 1, "A trailing terminator must not invent another record.")
    End Sub
End Class
