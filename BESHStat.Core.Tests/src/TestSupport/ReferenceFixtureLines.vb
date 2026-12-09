Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.IO
Imports System.Linq
Imports System.Text

'A test-only reader for a selected line in large immutable reference text.
'Every call owns its stream and buffers. There is no parsed-data or model cache.
Friend NotInheritable Class ReferenceFixtureLines
    Private Const BufferLength As Integer = 65536

    Private Sub New()
    End Sub

    Friend Shared Function ReadLine(path As String, index As Integer) As String
        If index < 0 OrElse String.IsNullOrEmpty(path) OrElse Not File.Exists(path) Then
            Return File.ReadLines(path).Skip(index).First()
        End If

        Using stream As New FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read),
              selected As New MemoryStream()
            Dim buffer(BufferLength - 1) As Byte
            Dim utf8 As New UTF8Encoding(False, True)
            Dim currentLine As Long = 0
            Dim count As Integer = stream.Read(buffer, 0, buffer.Length)
            While count > 0
                'Do not invent an encoding/invalid-byte or CR-line policy. A BOM,
                'non-ASCII prefix, or CR delegates to the original framework read.
                If Not IsAscii(utf8, buffer, count) OrElse Array.IndexOf(buffer, CByte(13), 0, count) >= 0 Then
                    Return File.ReadLines(path).Skip(index).First()
                End If

                Dim offset As Integer = 0
                While offset < count
                    Dim ending As Integer = Array.IndexOf(buffer, CByte(10), offset, count - offset)
                    If currentLine = index Then
                        Dim length As Integer = If(ending < 0, count - offset, ending - offset)
                        selected.Write(buffer, offset, length)
                        If ending >= 0 Then Return Encoding.UTF8.GetString(selected.ToArray())
                    End If
                    If ending < 0 Then Exit While
                    currentLine += 1
                    offset = ending + 1
                End While
                count = stream.Read(buffer, 0, buffer.Length)
            End While

            If currentLine = index AndAlso selected.Length > 0 Then
                Return Encoding.UTF8.GetString(selected.ToArray())
            End If
        End Using

        'In particular, a final terminator does not fabricate an extra empty row.
        'The framework retains its precise empty/past-end exception and message.
        Return File.ReadLines(path).Skip(index).First()
    End Function

    Private Shared Function IsAscii(utf8 As UTF8Encoding, buffer As Byte(), count As Integer) As Boolean
        Try
            'Valid non-ASCII UTF8 uses fewer UTF16 code units than input bytes.
            'Invalid/split sequences are not guessed; they use the original read.
            Return utf8.GetCharCount(buffer, 0, count) = count
        Catch invalidUtf8 As DecoderFallbackException
            Return False
        End Try
    End Function
End Class
