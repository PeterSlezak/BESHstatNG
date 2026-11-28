Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.ExcelCommon

Friend NotInheritable Class OptionalChartInputGuard61
    Implements IDisposable
    Private ReadOnly _document As WindowsDocumentLifecycle
    Private ReadOnly _destination As WindowsDocumentLifecycle
    Private ReadOnly _current As Func(Of Boolean)
    Private ReadOnly _sources As DocumentLifecycleLease()
    Private _detach As System.Action
    Private _frozen As Boolean, _disposed As Boolean
    Friend Sub New(document As WindowsDocumentLifecycle,current As Func(Of Boolean),Optional sources As IEnumerable(Of DocumentLifecycleLease)=Nothing,Optional destination As WindowsDocumentLifecycle=Nothing)
        _document=document : _current=current : _destination=destination
        _sources=If(sources,Array.Empty(Of DocumentLifecycleLease)()).ToArray()
    End Sub
    Friend Sub AttachDetach(detach As System.Action)
        _detach=detach
    End Sub
    Friend Sub NoticeDataChange(book As String,sheet As String)
        If _frozen Then Return
        For Each lease In _sources
            If (book Is Nothing OrElse lease.Binding.WorkbookIdentity=book) AndAlso (sheet Is Nothing OrElse lease.Binding.WorksheetIdentity=sheet) Then lease.Invalidate(DocumentInvalidationReason.DocumentChanged)
        Next
    End Sub
    Friend Sub EnsureCurrent()
        If _disposed Then Throw New DocumentLifecycleException(DocumentInvalidationReason.ContextDisposed)
        If Not _current() Then Throw New DocumentLifecycleException(DocumentInvalidationReason.SelectionChanged)
        If Not _frozen Then _document.EnsureCurrent()
        _destination?.EnsureCurrent()
    End Sub
    Friend Function Checkpoint() As Boolean
        'Synchronous GUI routes have no Cancel button. Closing/disposal, stale
        'selection/source and destination retirement are reachable checkpoints.
        EnsureCurrent() : Return False
    End Function
    Friend Sub WatchOutput(observe As Func(Of DocumentLifecycleSnapshot))
        EnsureCurrent()
        _destination?.Watch(observe)
        EnsureCurrent()
    End Sub
    Friend Sub FreezeInput()
        EnsureCurrent()
        'Freeze only source observation; keep the explicit destination lease live
        'through consent/write/box/chart. Own output must not invalidate inputs.
        _detach?.Invoke() : _detach=Nothing
        _document.Dispose() : _frozen=True
    End Sub
    Public Sub Dispose() Implements IDisposable.Dispose
        If _disposed Then Return
        _disposed=True
        Try
            _detach?.Invoke() : _detach=Nothing
        Finally
            Try : _document.Dispose() : Finally : _destination?.Dispose() : End Try
        End Try
    End Sub
End Class

Friend NotInheritable Class GuardedChartProgress61
    Implements IProgressReporter
    Private ReadOnly _guard As OptionalChartInputGuard61, _inner As IProgressReporter
    Friend Sub New(guard As OptionalChartInputGuard61,inner As IProgressReporter)
        _guard=guard : _inner=inner
    End Sub
    Public Sub Report(percent As Integer,Optional message As String=Nothing) Implements IProgressReporter.Report
        _guard.EnsureCurrent() : _inner?.Report(percent,message) : _guard.EnsureCurrent()
    End Sub
End Class

Friend NotInheritable Class WindowsPreparedMannWhitney59
    Friend Sub New(tables As List(Of ResultTable),box As graphics.BoxPlot,snapshot As MannWhitneyRankHistogram59)
        Me.Tables=tables : Me.Box=box : Me.RankHistogram=snapshot
    End Sub
    Friend ReadOnly Property Tables As List(Of ResultTable)
    Friend ReadOnly Property Box As graphics.BoxPlot
    Friend ReadOnly Property RankHistogram As MannWhitneyRankHistogram59
End Class
Friend NotInheritable Class WindowsMannWhitney59
    Private Sub New()
    End Sub
    Friend Shared Function Prepare(data As MultiGroupsUnpairedData,shift As Boolean,descriptive As Boolean,boxSummary As Boolean,rankHistogram As Boolean,alpha As Double,Optional progress As IProgressReporter=Nothing) As WindowsPreparedMannWhitney59
        Dim mw As New nonparametric.MannWhitney(data.X,data.varNames(0),data.varNames(1))
        mw.Compute(progress)
        If shift Then mw.ComputeShift(alpha)
        Dim tables=mw.wrapResults(),snapshot=If(rankHistogram,mw.RankHistogram,Nothing)
        If snapshot IsNot Nothing AndAlso Not snapshot.Available Then tables(0).AddFootnote(snapshot.Diagnostic)
        If descriptive Then tables.Add(WindowsAssumptionReportAdapter.Descriptive(data))
        Dim box As graphics.BoxPlot=Nothing
        If boxSummary Then
            box=New graphics.BoxPlot(data.X,data.varNames) : box.Calculate() : box.CalcForPlotting()
            tables.Add(box.wrapResults())
        End If
        Return New WindowsPreparedMannWhitney59(tables,box,snapshot)
    End Function
End Class
