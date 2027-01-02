Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Threading
Imports BESHStatNG.Core.Nca

Namespace Nca
    ''' <summary>One host runtime's private NCA worksheet adapter and bounded snapshot store.
    ''' Only the host can supply verified workbook epochs and producer identities.</summary>
    Public NotInheritable Class NcaFormulaStore
        Private Const TokenPrefix As String = "NCA:1:"
        Private Const MaxReusableInputCells As Integer = 4096
        Private Shared ReadOnly Headers As String() = {"Endpoint", "Value", "Unit", "Status", "Tail"}
        Private ReadOnly _gate As New Object()
        Private ReadOnly _capacity As Integer
        Private ReadOnly _lru As New LinkedList(Of Binding)()
        Private ReadOnly _tokens As New Dictionary(Of String, LinkedListNode(Of Binding))(StringComparer.Ordinal)
        Private ReadOnly _producers As New Dictionary(Of Tuple(Of String, String), LinkedListNode(Of Binding))()

        Public Sub New(Optional capacity As Integer = 64)
            If capacity < 1 Then Throw New ArgumentOutOfRangeException(NameOf(capacity))
            _capacity = capacity
        End Sub

        Public Function Invoke(id As String, args As Object(), Optional workbook As String = Nothing,
                               Optional producer As String = Nothing, Optional maxInputCells As Long = Long.MaxValue,
                               Optional maxOutputCells As Long = Long.MaxValue, Optional sourceIdentity As String = Nothing,
                               Optional cancellation As CancellationToken = Nothing) As Object
            Return InvokeCore(id, args, workbook, producer, maxInputCells, maxOutputCells, sourceIdentity, cancellation, False)
        End Function

        ''' <summary>Reads PARAMS together with the stored profile variant for wire validation.</summary>
        Public Function ReadParameterSpill(args As Object(), workbook As String, maxInputCells As Long,
                                           maxOutputCells As Long) As Object
            Return InvokeCore(NcaFormulaCatalog.ParametersId, args, workbook, Nothing, maxInputCells, maxOutputCells,
                              Nothing, CancellationToken.None, True)
        End Function

        Private Function InvokeCore(id As String, args As Object(), workbook As String, producer As String,
                                    maxInputCells As Long, maxOutputCells As Long, sourceIdentity As String,
                                    cancellation As CancellationToken, includeSpillProfile As Boolean) As Object
            Dim input As New NcaFormulaInput(args, cancellation)
            If id = NcaFormulaCatalog.HandleId Then
                SyncLock _gate
                    Return Create(input, args, workbook, producer, maxInputCells, sourceIdentity, cancellation)
                End SyncLock
            End If
            Try
                Dim errorValue = input.PrecedentError(maxInputCells)
                If errorValue IsNot Nothing Then Return errorValue
                If id = NcaFormulaCatalog.ParametersId Then
                    If args Is Nothing OrElse args.Length <> 1 Then Return ErrorResult(NcaFormulaInput.InvalidValue)
                    Return Parameters(input.Argument(0), workbook, maxOutputCells, includeSpillProfile)
                End If
                Dim descriptor = NcaFormulaCatalog.Find(id)
                If descriptor Is Nothing Then Return ErrorResult(NcaFormulaInput.InvalidValue)
                Dim validation = input.Prepare(descriptor)
                Dim prepared = validation.Prepared(0)
                Dim result = If(descriptor.RequiresDose,
                                NcaWorksheet.Run(validation, cancellation).Results(0),
                                NcaEngine.RunWithoutDose(prepared.Points, prepared.Options, cancellation))
                Dim metric = result.Metrics.First(Function(item) item.Id = descriptor.Metric)
                If metric.Value.HasValue Then Return metric.Value.Value
                Dim invalidNumber = IsNumericLimit(metric.Status) OrElse metric.Status = NcaEngine.NonpositiveBolusOrigin
                Return ErrorResult(If(invalidNumber, NcaFormulaInput.InvalidNumber, NcaFormulaInput.Unavailable))
            Catch ex As NcaFormulaInputException
                Return ex.ErrorValue
            Catch ex As OperationCanceledException
                Return ErrorResult(NcaFormulaInput.InvalidNumber)
            End Try
        End Function

        Public Sub InvalidateProducer(workbook As String, producer As String)
            InvalidateProducers(workbook, Function(candidate) candidate = producer)
        End Sub

        Public Sub InvalidateProducers(workbook As String, matches As Func(Of String, Boolean))
            If String.IsNullOrEmpty(workbook) OrElse matches Is Nothing Then Return
            SyncLock _gate
                For Each entry In _producers.Values.Where(
                    Function(node) node.Value.Scope.Item1 = workbook AndAlso matches(node.Value.Scope.Item2)).ToArray()
                    Remove(entry)
                Next
            End SyncLock
        End Sub

        Public Sub InvalidateWorkbook(workbook As String)
            InvalidateProducers(workbook, Function(producer) True)
        End Sub

        Public Sub Clear()
            SyncLock _gate
                _producers.Clear()
                _tokens.Clear()
                _lru.Clear()
            End SyncLock
        End Sub

        Private Function Create(input As NcaFormulaInput, args As Object(), workbook As String, producer As String,
                                maxInputCells As Long, sourceIdentity As String, cancellation As CancellationToken) As Object
            Dim old As LinkedListNode(Of Binding) = Nothing
            Dim scoped = Not String.IsNullOrWhiteSpace(workbook) AndAlso Not String.IsNullOrWhiteSpace(producer)
            Dim scope = Tuple.Create(workbook, producer)
            If scoped Then _producers.TryGetValue(scope, old)
            Try
                Dim precedent = input.PrecedentError(maxInputCells)
                If precedent IsNot Nothing Then Return precedent
                Dim validation = input.Prepare(Nothing)
                If Not scoped Then Return ErrorResult(NcaFormulaInput.Unavailable)

                Dim key = ReuseKey(args, sourceIdentity)
                If old IsNot Nothing AndAlso key IsNot Nothing AndAlso old.Value.Key IsNot Nothing AndAlso
                    key.SequenceEqual(old.Value.Key) Then
                    Dim reused = old
                    Touch(reused)
                    old = Nothing
                    Return reused.Value.Token
                End If

                Dim result = NcaWorksheet.Run(validation, cancellation).Results(0)
                If result.Metrics.Any(Function(metric) IsNumericLimit(metric.Status)) Then
                    Return ErrorResult(NcaFormulaInput.InvalidNumber)
                End If
                Dim token = TokenPrefix & Guid.NewGuid().ToString("N")
                Dim snapshot = New Binding(scope, token, key, result, validation.Prepared(0).Options)
                If old IsNot Nothing Then
                    Remove(old)
                    old = Nothing
                End If
                Dim entry = _lru.AddLast(snapshot)
                _tokens.Add(snapshot.Token, entry)
                _producers.Add(scope, entry)
                If _lru.Count > _capacity Then Remove(_lru.First)
                Return token
            Catch ex As NcaFormulaInputException
                Return ex.ErrorValue
            Catch ex As OperationCanceledException
                Return ErrorResult(NcaFormulaInput.InvalidNumber)
            Finally
                ' Even an inadmissible edit invalidates the previous result from this producer.
                If old IsNot Nothing Then Remove(old)
            End Try
        End Function

        Private Function Parameters(value As Object, workbook As String, maxCells As Long,
                                    includeProfile As Boolean) As Object
            Dim token = TryCast(value, String)
            Dim parsed As Guid
            If token Is Nothing OrElse Not token.StartsWith(TokenPrefix, StringComparison.Ordinal) OrElse
                token.Length <> TokenPrefix.Length + 32 OrElse Not Guid.TryParseExact(token.Substring(TokenPrefix.Length), "N", parsed) Then
                Return ErrorResult(NcaFormulaInput.InvalidValue)
            End If
            SyncLock _gate
                Dim entry As LinkedListNode(Of Binding) = Nothing
                If String.IsNullOrWhiteSpace(workbook) OrElse Not _tokens.TryGetValue(token, entry) OrElse
                    entry.Value.Scope.Item1 <> workbook Then Return ErrorResult(NcaFormulaInput.Unavailable)
                If entry.Value.Cells.LongLength > maxCells Then Return ErrorResult(NcaFormulaInput.InvalidNumber)
                Touch(entry)
                Dim cells = DirectCast(entry.Value.Cells.Clone(), Object(,))
                If Not includeProfile Then Return cells
                Return New NcaParameterSpill(cells, entry.Value.Route, entry.Value.HasPartial, entry.Value.HasCutoff)
            End SyncLock
        End Function

        Private Sub Touch(entry As LinkedListNode(Of Binding))
            _lru.Remove(entry)
            _lru.AddLast(entry)
        End Sub

        Private Sub Remove(entry As LinkedListNode(Of Binding))
            _lru.Remove(entry)
            _tokens.Remove(entry.Value.Token)
            _producers.Remove(entry.Value.Scope)
        End Sub

        Private Shared Function IsNumericLimit(status As String) As Boolean
            Return status.EndsWith("numeric-limit", StringComparison.Ordinal)
        End Function

        Private Shared Function ErrorResult(code As String) As SpreadsheetExcelErrorValue
            Return New SpreadsheetExcelErrorValue(code)
        End Function

        ' Exact typed comparison for small profiles. Large profiles still work, with a fresh binding
        ' on recalculation and without holding a second large copy of the input in the cache.
        Private Shared Function ReuseKey(args As Object(), sourceIdentity As String) As Byte()
            Dim total = args.Sum(Function(arg) If(TryCast(arg, Object(,))?.LongLength, 1L))
            If total > MaxReusableInputCells OrElse If(sourceIdentity?.Length, 0) > MaxReusableInputCells Then Return Nothing
            Using bytes As New MemoryStream(), writer As New BinaryWriter(bytes, Encoding.UTF8, leaveOpen:=True)
                writer.Write(If(sourceIdentity, ""))
                For position = 0 To 15
                    Dim arg = If(position < args.Length, args(position), Nothing)
                    Dim matrix = TryCast(arg, Object(,))
                    writer.Write(matrix IsNot Nothing)
                    If matrix Is Nothing Then
                        WriteCell(writer, NcaFormulaInput.CellValue(arg))
                    Else
                        writer.Write(matrix.GetLength(0))
                        writer.Write(matrix.GetLength(1))
                        For Each cell In matrix
                            WriteCell(writer, NcaFormulaInput.CellValue(cell))
                        Next
                    End If
                Next
                writer.Flush()
                Return bytes.ToArray()
            End Using
        End Function

        Private Shared Sub WriteCell(writer As BinaryWriter, value As Object)
            If value Is Nothing Then
                writer.Write(CByte(TypeCode.Empty))
            Else
                Dim kind = Type.GetTypeCode(value.GetType())
                writer.Write(CByte(kind))
                Select Case kind
                    Case TypeCode.Object  ' The only accepted nonprimitive cell is a blank marker.
                    Case TypeCode.Boolean : writer.Write(DirectCast(value, Boolean))
                    Case TypeCode.String : writer.Write(DirectCast(value, String))
                    Case Else : writer.Write(Convert.ToDouble(value, CultureInfo.InvariantCulture))
                End Select
            End If
        End Sub

        Private NotInheritable Class Binding
            Friend Sub New(scope As Tuple(Of String, String), token As String, key As Byte(), result As NcaResult, options As NcaOptions)
                Me.Scope = scope
                Me.Token = token
                Me.Key = key
                Me.Route = options.Route
                Me.HasPartial = options.PartialStart.HasValue
                Me.HasCutoff = options.Cutoff.HasValue
                Dim remaining = result.Metrics.ToDictionary(Function(metric) metric.Id)
                ReDim Cells(remaining.Count, Headers.Length - 1)
                For column = 0 To Headers.Length - 1
                    Cells(0, column) = Headers(column)
                Next
                Dim row = 1
                For Each descriptor In NcaFormulaCatalog.Scalars
                    Dim label = descriptor.Suffix
                    If route = NcaRoute.EV AndAlso descriptor.RequiresDose Then
                        label = If(descriptor.Metric.StartsWith("cl-", StringComparison.Ordinal), "CL/F", "Vz/F") &
                            If(descriptor.Tail = "fitted", "_pre", "")
                    End If
                    SetRow(row, label, remaining(descriptor.Metric), descriptor.Tail)
                    remaining.Remove(descriptor.Metric)
                    row += 1
                Next
                For Each metric In result.Metrics
                    If Not remaining.ContainsKey(metric.Id) Then Continue For
                    SetRow(row, metric.Id, metric, If(metric.Id.EndsWith("-fitted", StringComparison.Ordinal), "fitted", "observed"))
                    row += 1
                Next
            End Sub

            Friend ReadOnly Property Scope As Tuple(Of String, String)
            Friend ReadOnly Property Token As String
            Friend ReadOnly Property Key As Byte()
            Friend ReadOnly Property Route As NcaRoute
            Friend ReadOnly Property HasPartial As Boolean
            Friend ReadOnly Property HasCutoff As Boolean
            Friend ReadOnly Cells As Object(,)

            Private Sub SetRow(row As Integer, label As String, metric As NcaMetric, tail As String)
                Cells(row, 0) = label
                If metric.Value.HasValue Then Cells(row, 1) = metric.Value.Value
                Cells(row, 2) = metric.Unit
                Cells(row, 3) = metric.Status
                Cells(row, 4) = tail
            End Sub
        End Class
    End Class

    ''' <summary>One detached parameter table and the variant that determines its row set.</summary>
    Public NotInheritable Class NcaParameterSpill
        Friend Sub New(cells As Object(,), route As NcaRoute, hasPartial As Boolean, hasCutoff As Boolean)
            Me.Cells = cells
            Me.Route = route
            Me.HasPartial = hasPartial
            Me.HasCutoff = hasCutoff
        End Sub

        Public ReadOnly Property Cells As Object(,)
        Public ReadOnly Property Route As NcaRoute
        Public ReadOnly Property HasPartial As Boolean
        Public ReadOnly Property HasCutoff As Boolean
    End Class
End Namespace
