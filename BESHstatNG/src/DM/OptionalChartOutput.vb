Option Strict On
Imports BESHStatNG.Excel.Common
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.AppInfrastructure

'Immutable operation-local destination. Host callbacks resolve selected owners;
'the mode policy and writer dispatch are shared by the real form and managed tests.
Friend NotInheritable Class OptionalChartDestinationSnapshot
    Private Sub New(kind As Integer, book As Object, sheet As Object, address As String)
        Me.Kind = kind : Me.Workbook = book : Me.Worksheet = sheet : Me.Address = address
    End Sub
    Friend ReadOnly Property Kind As Integer
    Friend ReadOnly Property Workbook As Object
    Friend ReadOnly Property Worksheet As Object
    Friend ReadOnly Property Address As String

    Friend Shared Function Capture(kind As Integer, sourceWorkbook As Func(Of Object), readAddress As Func(Of String),
                                   resolveRange As Func(Of String, Tuple(Of Object, Object))) As OptionalChartDestinationSnapshot
        Select Case kind
            Case 2
                'No existing destination, including a disabled control's owner.
                Return New OptionalChartDestinationSnapshot(2, Nothing, Nothing, Nothing)
            Case 1
                Dim book = sourceWorkbook()
                If book Is Nothing Then Throw New ArgumentException("The selected data workbook is no longer available.")
                Return New OptionalChartDestinationSnapshot(1, book, Nothing, Nothing)
            Case 0
                'The host callback is the strict RefEdit.OutputAddress validator.
                'Capture its concrete address once; the writer never re-reads it.
                Dim address = readAddress()
                Dim selected = resolveRange(address)
                If selected Is Nothing OrElse selected.Item1 Is Nothing OrElse selected.Item2 Is Nothing Then Throw New ArgumentException("The selected output workbook or worksheet is no longer available.")
                Return New OptionalChartDestinationSnapshot(0, selected.Item1, selected.Item2, address)
            Case Else
                Throw New ArgumentException("Unsupported output destination.")
        End Select
    End Function

    Friend Function AcquireWriter(newBook As Func(Of ExcelDnaResultWriter), newSheet As Func(Of Object, ExcelDnaResultWriter),
                                  existingRange As Func(Of Object, Object, String, ExcelDnaResultWriter)) As ExcelDnaResultWriter
        Dim writer As ExcelDnaResultWriter = Nothing
        OptionalChartOutput.AcquireTarget(Kind, Sub() writer = newBook(),
            Sub() writer = newSheet(Workbook), Sub() writer = existingRange(Workbook, Worksheet, Address))
        If writer Is Nothing Then Throw New InvalidOperationException("The selected output destination did not return a writer.")
        Return writer
    End Function
End Class

'Only host effects are injectable. Capture, mode/version guards, target planning,
'dispatch and created-target binding remain in the shipping form implementation.
Friend NotInheritable Class OptionalChartCaptureOperations
    Friend Property CreateLifecycle As Func(Of Boolean, WindowsDocumentLifecycle)
    Friend Property CaptureSources As Action(Of WindowsDocumentLifecycle, ICollection(Of DocumentLifecycleLease), Boolean)
    Friend Property SourceWorkbook As Func(Of Object)
    Friend Property ReadOutputAddress As Func(Of String)
    Friend Property ResolveOutput As Func(Of String, Tuple(Of Object, Object))
    Friend Property ObserveDestination As Func(Of Object, Object, DocumentLifecycleSnapshot)
    Friend Property AttachInputEvents As Action(Of OptionalChartInputGuard)
    Friend Property NewWorkbookWriter As Func(Of ExcelDnaResultWriter)
    Friend Property NewWorksheetWriter As Func(Of Object, ExcelDnaResultWriter)
    Friend Property RangeWriter As Func(Of Object, Object, String, ExcelDnaResultWriter)
    Friend Property WriterTarget As Func(Of ExcelDnaResultWriter, Tuple(Of Object, Object))
End Class

'Writer/consent/placement boundary used by the legacy MW and standalone
'homogeneity routes. Inference and valid numeric output never depend on a chart.
Friend NotInheritable Class OptionalChartOutput
    Private Sub New()
    End Sub
    Friend Shared Sub AcquireTarget(kind As Integer,newWorkbook As System.Action,newWorksheet As System.Action,existingRange As System.Action)
        Select Case kind
            Case 2 : newWorkbook()
            Case 1 : newWorksheet()
            Case 0 : existingRange()
            Case Else : Throw New ArgumentException("Unsupported output destination.")
        End Select
    End Sub
    Friend Shared Sub Execute(approved As Func(Of Boolean),write As System.Action,box As Func(Of Double),draw As Action(Of Double),reportBottom As Func(Of Double),Optional cancellation As Func(Of Boolean)=Nothing,Optional chartFailure As Action(Of Exception)=Nothing)
        Dim checkpoint As System.Action=Sub()
                                            If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                        End Sub
        checkpoint()
        If Not approved() Then Return
        checkpoint() : write()
        checkpoint()
        If draw Is Nothing Then
            If box IsNot Nothing Then box()
            Return
        End If
        Dim bottom=reportBottom()
        If box IsNot Nothing Then bottom=Math.Max(bottom,box())
        checkpoint()
        Try
            draw(bottom+24)
        Catch ex As OperationCanceledException
            Throw
        Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
            Throw
        Catch ex As Exception
            If chartFailure Is Nothing Then Throw
            chartFailure(ex)
        End Try
    End Sub
End Class


'MW-only owner-selected order. The shared report-first Execute above is unchanged.
'Callbacks retain the returned owned chart; this policy never discovers native charts.
Friend NotInheritable Class MannWhitneyChartOutput
    Private Sub New()
    End Sub
    Friend Shared Sub Execute(Of T As Class)(approved As Func(Of Boolean),create As Func(Of T),write As System.Action,box As Func(Of Double),reportBottom As Func(Of Double),move As Action(Of T,Double),discard As Action(Of T),Optional cancellation As Func(Of Boolean)=Nothing,Optional chartFailure As Action(Of Exception)=Nothing)
        Dim checkpoint As System.Action=Sub()
                                            If cancellation IsNot Nothing AndAlso cancellation() Then Throw New OperationCanceledException()
                                        End Sub
        checkpoint()
        If Not approved() Then Return
        checkpoint()
        Dim owned As T=Nothing,finalized=False,pending As Exception=Nothing
        Try
            Try
                owned=create()
                If owned Is Nothing Then Throw New InvalidOperationException("Histogram creation returned no owned chart.")
            Catch ex As OperationCanceledException
                Throw
            Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
                Throw
            Catch ex As Exception
                pending=ex
            End Try
            checkpoint() 'After creation and before any report write.
            write()
            checkpoint()
            Dim bottom=reportBottom()
            checkpoint() 'Before the optional box; its extent excludes the histogram.
            If box IsNot Nothing Then
                bottom=Math.Max(bottom,box())
                checkpoint()
            End If
            If owned IsNot Nothing Then
                Try
                    move(owned,bottom+24)
                    checkpoint()
                Catch ex As OperationCanceledException
                    Throw
                Catch ex As Global.BESHStatNG.Excel.Common.DocumentLifecycleException
                    Throw
                Catch ex As Exception
                    pending=ex
                End Try
            End If
            finalized=(owned IsNot Nothing AndAlso pending Is Nothing)
        Finally
            If owned IsNot Nothing AndAlso Not finalized Then
                Try : discard(owned) : Catch : End Try
            End If
        End Try
        If pending IsNot Nothing Then
            checkpoint()
            If chartFailure Is Nothing Then Throw pending
            chartFailure(pending) 'Tables really succeeded; at most one chart-only notice.
        End If
    End Sub
End Class
