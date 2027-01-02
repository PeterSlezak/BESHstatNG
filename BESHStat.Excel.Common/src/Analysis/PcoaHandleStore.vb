Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Linq

''' <summary>Bounded transient snapshots; the host supplies the verified workbook scope.</summary>
Public NotInheritable Class PcoaHandleStore
    Private Const Prefix As String = "PCOA:"
    Public Const MaximumHandles As Integer = 16
    Private Shared ReadOnly Lifetime As Long = CLng(Stopwatch.Frequency) * 60 * 30

    Private NotInheritable Class Entry
        Friend ReadOnly Scope As String
        Friend ReadOnly Snapshot As PcoaAnalysisResult
        Friend ReadOnly Created As Long

        Friend Sub New(scope As String, snapshot As PcoaAnalysisResult, created As Long)
            Me.Scope = scope
            Me.Snapshot = snapshot
            Me.Created = created
        End Sub
    End Class

    Private ReadOnly clock As Func(Of Long)

    Public Sub New()
        Me.New(AddressOf Stopwatch.GetTimestamp)
    End Sub

    Friend Sub New(clock As Func(Of Long))
        If clock Is Nothing Then Throw New ArgumentNullException(NameOf(clock))
        Me.clock = clock
    End Sub

    Private ReadOnly gate As New Object()
    Private ReadOnly entries As New Dictionary(Of String, Entry)(StringComparer.Ordinal)
    Private ReadOnly insertionOrder As New LinkedList(Of String)()

    Public Function Publish(scope As String, snapshot As PcoaAnalysisResult) As String
        Return PublishReserved(scope, ReserveKey(), snapshot)
    End Function

    Friend Shared Function ReserveKey() As String
        Return Prefix & Guid.NewGuid().ToString("N")
    End Function

    Friend Function PublishReserved(scope As String, key As String, snapshot As PcoaAnalysisResult) As String
        If String.IsNullOrEmpty(scope) Then Throw New ArgumentException("Workbook identity is unavailable.")
        If snapshot Is Nothing Then Throw New ArgumentNullException(NameOf(snapshot))
        SyncLock gate
            Dim now = clock.Invoke()
            Expire(now)
            If entries.ContainsKey(key) Then Throw New InvalidOperationException("The PCoA handle is already published.")
            If entries.Count = MaximumHandles Then Remove(insertionOrder.First)
            entries.Add(key, New Entry(scope, snapshot, now))
            insertionOrder.AddLast(key)
            Return key
        End SyncLock
    End Function

    Public Function Read(scope As String, handle As String) As PcoaAnalysisResult
        If String.IsNullOrEmpty(scope) OrElse handle Is Nothing OrElse handle.Length <> 37 OrElse
            Not handle.StartsWith(Prefix, StringComparison.Ordinal) Then Return Nothing
        SyncLock gate
            Expire(clock.Invoke())
            Dim found As Entry = Nothing
            Return If(entries.TryGetValue(handle, found) AndAlso
                      String.Equals(scope, found.Scope, StringComparison.Ordinal), found.Snapshot, Nothing)
        End SyncLock
    End Function

    Public Sub Invalidate(scope As String, Optional handle As String = Nothing)
        SyncLock gate
            Dim node = insertionOrder.First
            While node IsNot Nothing
                Dim following = node.Next
                If (handle Is Nothing OrElse node.Value = handle) AndAlso String.Equals(entries(node.Value).Scope, scope, StringComparison.Ordinal) Then
                    Remove(node)
                End If
                node = following
            End While
        End SyncLock
    End Sub

    Public Sub Clear()
        SyncLock gate
            insertionOrder.Clear()
            entries.Clear()
        End SyncLock
    End Sub

    Private Sub Expire(now As Long)
        While insertionOrder.First IsNot Nothing AndAlso now - entries(insertionOrder.First.Value).Created >= Lifetime
            Remove(insertionOrder.First)
        End While
    End Sub

    Private Sub Remove(node As LinkedListNode(Of String))
        entries.Remove(node.Value)
        insertionOrder.Remove(node)
    End Sub
End Class
