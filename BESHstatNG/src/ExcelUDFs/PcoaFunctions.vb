Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Runtime.InteropServices
Imports Microsoft.Office.Interop.Excel
Imports ExcelDna.Integration
Imports BESHStatNG.Excel.Common

Namespace WorksheetFunctions
    Public Module PcoaFunctions
        Private ReadOnly handleStore As New PcoaHandleStore(AddressOf HandleTimestamp)
        Private subscribedApplication As AppEvents_Event
        Private ReadOnly requestGate As New Object()
        Private ReadOnly requests As New Dictionary(Of Tuple(Of String, String), FitRequest)
        Private Const MaximumRequests As Integer = 32
        Private ReadOnly requestLifetime As Long = CLng(Stopwatch.Frequency) * 60 * 30
#If DEBUG Then
        <ThreadStatic>
        Friend SimulatedCallerScope As String
        <ThreadStatic>
        Friend SimulatedCallerCell As String
        <ThreadStatic>
        Friend SimulatedScheduler As Func(Of String, Func(Of CancellationToken, Task(Of Object)), Object)
        <ThreadStatic>
        Friend SimulatedFitStarting As Action(Of CancellationToken)
        <ThreadStatic>
        Friend SimulatedInputLimit As Long?
        <ThreadStatic>
        Friend SimulatedOutputLimit As Long?
        <ThreadStatic>
        Friend SimulatedReferenceReader As Func(Of ExcelReference, Object)
        <ThreadStatic>
        Friend SimulatedHandleTime As Long?
#End If

        Private Function HandleTimestamp() As Long
#If DEBUG Then
            If SimulatedHandleTime.HasValue Then Return SimulatedHandleTime.Value
#End If
            Return Stopwatch.GetTimestamp()
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_FIT", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Fits exact principal coordinates analysis asynchronously and returns a transient workbook-local handle.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_FIT(
            <ExcelArgument(AllowReference:=True, Name:="data", Description:="Input distances or raw observations.")> data As Object,
            <ExcelArgument(Name:="inputMode", Description:="distance, raw or condensed.")> Optional inputMode As Object = Nothing,
            <ExcelArgument(Name:="dimensions", Description:="Fixed integer, all or cumulative fraction.")> Optional dimensions As Object = Nothing,
            <ExcelArgument(Name:="correction", Description:="none, lingoes or cailliez.")> Optional correction As Object = Nothing,
            <ExcelArgument(Name:="metric", Description:="Raw distance metric.")> Optional metric As Object = Nothing,
            <ExcelArgument(Name:="standardize", Description:="TRUE for sample column z-scores.")> Optional standardize As Object = Nothing,
            <ExcelArgument(Name:="layout", Description:="none, columns, rows or both.")> Optional layout As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="labels", Description:="An aligned object ID vector.")> Optional labels As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="weights", Description:="An aligned positive weight vector.")> Optional weights As Object = Nothing,
            <ExcelArgument(Name:="minkowskiP", Description:="Minkowski p, default 2.")> Optional minkowskiP As Object = Nothing,
            <ExcelArgument(Name:="missing", Description:="fail or listwise for raw rows.")> Optional missing As Object = Nothing,
            <ExcelArgument(Name:="warnNegative", Description:="FALSE, TRUE or a numeric ratio.")> Optional warnNegative As Object = Nothing
        ) As Object
            Return FitFormula(True, data, inputMode, dimensions, correction, metric, standardize, layout, labels, weights, minkowskiP, missing, warnNegative)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Spills retained positive coordinates with input-object IDs from exact principal coordinates analysis.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA(
            <ExcelArgument(AllowReference:=True, Name:="data", Description:="Input distances or raw observations.")> data As Object,
            <ExcelArgument(Name:="inputMode", Description:="distance, raw or condensed.")> Optional inputMode As Object = Nothing,
            <ExcelArgument(Name:="dimensions", Description:="Fixed integer, all or cumulative fraction.")> Optional dimensions As Object = Nothing,
            <ExcelArgument(Name:="correction", Description:="none, lingoes or cailliez.")> Optional correction As Object = Nothing,
            <ExcelArgument(Name:="metric", Description:="Raw distance metric.")> Optional metric As Object = Nothing,
            <ExcelArgument(Name:="standardize", Description:="TRUE for sample column z-scores.")> Optional standardize As Object = Nothing,
            <ExcelArgument(Name:="layout", Description:="none, columns, rows or both.")> Optional layout As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="labels", Description:="An aligned object ID vector.")> Optional labels As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="weights", Description:="An aligned positive weight vector.")> Optional weights As Object = Nothing,
            <ExcelArgument(Name:="minkowskiP", Description:="Minkowski p, default 2.")> Optional minkowskiP As Object = Nothing,
            <ExcelArgument(Name:="missing", Description:="fail or listwise for raw rows.")> Optional missing As Object = Nothing,
            <ExcelArgument(Name:="warnNegative", Description:="FALSE, TRUE or a numeric ratio.")> Optional warnNegative As Object = Nothing
        ) As Object
            Return FitFormula(False, data, inputMode, dimensions, correction, metric, standardize, layout, labels, weights, minkowskiP, missing, warnNegative)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_SUMMARY", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns fit settings, signed diagnostics and goodness of fit.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_SUMMARY(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object
        ) As Object
            Return Query("summary", handle)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_EIGEN", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns the signed spectrum for the original or effective geometry.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_EIGEN(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object,
            <ExcelArgument(Name:="stage", Description:="effective (default) or original.")> Optional stage As Object = Nothing
        ) As Object
            Return Query("eigen", handle, stage)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_SCORES", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns retained positive or material negative object coordinates.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_SCORES(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object,
            <ExcelArgument(Name:="axisKind", Description:="positive (default) or negative.")> Optional axisKind As Object = Nothing,
            <ExcelArgument(Name:="headers", Description:="Include column headings (default TRUE).")> Optional headers As Object = Nothing
        ) As Object
            Return Query("scores", handle, axisKind, headers)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_MATRIX", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns a selected distance or centered matrix.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_MATRIX(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object,
            <ExcelArgument(Name:="matrixKind", Description:="original, effective, b, s, centered, weighted-centered, fitted or residuals.")> matrixKind As Object,
            <ExcelArgument(Name:="labels", Description:="Include object IDs (default TRUE).")> Optional labels As Object = Nothing
        ) As Object
            Return Query("matrix", handle, matrixKind, labels)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_PAIRS", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns original, effective and fitted distances and residuals for each pair.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_PAIRS(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object
        ) As Object
            Return Query("pairs", handle)
        End Function

        <ExcelFunction(Name:="BESH.MULTI.PCOA_VECTORS", Category:="BESHStatNG - Multivariate Analysis",
                       Description:="Returns weighted Pearson descriptor correlations with retained axes.", HelpTopic:=HelpLinks.FallbackBaseUrl & "/methods/principal-coordinates-analysis/")>
        Public Function PCOA_VECTORS(
            <ExcelArgument(Name:="handle", Description:="Handle returned by PCOA_FIT.")> handle As Object,
            <ExcelArgument(AllowReference:=True, Name:="descriptors", Description:="Aligned numeric descriptors or omitted for retained raw features.")> Optional descriptors As Object = Nothing,
            <ExcelArgument(Name:="headers", Description:="External descriptor headings (default TRUE).")> Optional headers As Object = Nothing
        ) As Object
            Return Query("vectors", handle, flags:=headers, descriptors:=descriptors)
        End Function

        Private Function FitFormula(publish As Boolean, data As Object, mode As Object, dimensions As Object, correction As Object,
                                    metric As Object, standardize As Object, layout As Object, labels As Object, weights As Object,
                                    minkowskiP As Object, missing As Object, warnNegative As Object) As Object
            Return Evaluate(Function()
                Dim caller As String = Nothing
                Dim scope = CallerScope(caller)
                If scope Is Nothing Then Return ExcelError.ExcelErrorNA
                Dim key = Tuple.Create(scope, caller)
                Dim request As FitRequest
                Dim cached As Object = Nothing
                Try
                    Dim args = {Scalar(mode), Scalar(dimensions), Scalar(correction), Scalar(metric), Scalar(standardize),
                                Scalar(layout), Scalar(minkowskiP), Scalar(missing), Scalar(warnNegative)}
                    Dim options = PcoaWorksheetContract.ReadOptions(args(0), args(1), args(2), args(3),
                        args(4), args(5), args(6), args(7), args(8))
                    Dim allowance As New WorksheetCellAllowance(InputLimit())
                    Dim mainShape = Admit(data, 70000, allowance, False)
                    PcoaApplicationService.CheckSelection(mainShape.Item1, mainShape.Item2, options)
                    Admit(labels, 128, allowance, True)
                    Admit(weights, 128, allowance, True)
                    Dim main = ReadBlock(data, mainShape)
                    Dim labelBlock = OptionalBlock(labels)
                    Dim weightBlock = OptionalBlock(weights)
                    Dim maximum = OutputLimit()
                    Dim identity = CaptureIdentity(args, {main, labelBlock, weightBlock}, publish, allowance.Maximum, maximum)
#If DEBUG Then
                    Dim beforeFit = SimulatedFitStarting
#End If
                    request = GetRequest(key, identity, publish, cached,
                        Function(token)
#If DEBUG Then
                            beforeFit?.Invoke(token)
#End If
                            Dim model = PcoaApplicationService.Fit(main, options, labelBlock, weightBlock, token, formulaIds:=True)
                            If publish Then Return model
                            Return UdfSpillPreparation.NormalizeBlanks(
                                PcoaWorksheetContract.Project(model, "scores", cancellation:=token, maximumCells:=maximum))
                        End Function)
                Catch
                    SyncLock requestGate
                        Retire(key)
                    End SyncLock
                    Throw
                End Try

                If cached IsNot Nothing Then Return cached
                Dim outcome As Object
#If DEBUG Then
                If SimulatedScheduler IsNot Nothing Then
                    outcome = SimulatedScheduler(request.Id, AddressOf request.Start)
                Else
#End If
                    outcome = ExcelAsyncUtil.RunTaskWithCancellation(Of Object)(
                        If(publish, "BESH.MULTI.PCOA_FIT", "BESH.MULTI.PCOA"), request.Id, AddressOf request.Start)
#If DEBUG Then
                End If
#End If
                If Not Object.Equals(outcome, request.Id) Then Return outcome

                SyncLock requestGate
                    Dim current As FitRequest = Nothing
                    If Not requests.TryGetValue(key, current) OrElse current IsNot request OrElse request.IsCancelled Then
                        Return ExcelError.ExcelErrorNA
                    End If
                    Dim result = request.Result
                    If TypeOf result Is ExcelError Then
                        Retire(key)
                        Return result
                    End If
                    request.Accepted = True
                    If publish Then
                        If request.Handle IsNot Nothing AndAlso handleStore.Read(scope, request.Handle) Is Nothing Then
                            Retire(key)
                            Return ExcelError.ExcelErrorNA
                        End If
                        If request.Handle Is Nothing Then request.Handle = handleStore.Publish(scope, DirectCast(result, PcoaAnalysisResult))
                        Return request.Handle
                    End If
                    Return result
                End SyncLock
            End Function)
        End Function

        Private Function GetRequest(key As Tuple(Of String, String), identity As Byte(), publish As Boolean,
                                    ByRef cached As Object, fit As Func(Of CancellationToken, Object)) As FitRequest
            SyncLock requestGate
                Dim now = Stopwatch.GetTimestamp()
                For Each expired In requests.Where(Function(pair) pair.Value.IsCancelled OrElse now - pair.Value.Created >= requestLifetime).
                    Select(Function(pair) pair.Key).ToArray()
                    Retire(expired)
                Next
                Dim current As FitRequest = Nothing
                If requests.TryGetValue(key, current) AndAlso identity.SequenceEqual(current.Identity) Then
                    If Not current.Accepted Then Return current
                    If Not publish Then
                        cached = current.Result
                        Return current
                    End If
                    If handleStore.Read(key.Item1, current.Handle) IsNot Nothing Then
                        cached = current.Handle
                        Return current
                    End If
                    ' The handle can expire or be evicted while its request is still retained.
                    ' Replace it within the same selection lock so this invocation schedules the refresh.
                End If
                Retire(key)
                If requests.Count >= MaximumRequests Then
                    Dim oldest = requests.Where(Function(pair) pair.Value.Accepted).OrderBy(Function(pair) pair.Value.Created).FirstOrDefault()
                    If oldest.Key Is Nothing Then Throw New OverflowException("Too many pending PCoA formula requests.")
                    Retire(oldest.Key)
                End If
                current = New FitRequest(identity, now, fit)
                requests.Add(key, current)
                Return current
            End SyncLock
        End Function

        Private Sub Retire(key As Tuple(Of String, String))
            Dim request As FitRequest = Nothing
            If Not requests.TryGetValue(key, request) Then Return
            requests.Remove(key)
            request.Cancel()
            If request.Handle IsNot Nothing Then handleStore.Invalidate(key.Item1, request.Handle)
        End Sub

        Private Function CaptureIdentity(arguments As SpreadsheetCellValue(), ranges As SpreadsheetRangeData(),
                                         publish As Boolean, input As Long?, output As Long?) As Byte()
            Using memory As New MemoryStream(), writer As New BinaryWriter(memory)
                writer.Write(publish)
                writer.Write(input.GetValueOrDefault(-1))
                writer.Write(output.GetValueOrDefault(-1))
                For Each argument In arguments
                    WriteIdentityCell(writer, argument)
                Next
                For Each range In ranges
                    writer.Write(range IsNot Nothing)
                    If range Is Nothing Then Continue For
                    writer.Write(range.RowCount)
                    writer.Write(range.ColumnCount)
                    writer.Write(range.StartRow)
                    writer.Write(range.StartColumn)
                    writer.Write(range.WorksheetId)
                    For Each row In range.Rows
                        For Each cell In row
                            WriteIdentityCell(writer, cell)
                        Next
                    Next
                Next
                writer.Flush()
                Return memory.ToArray()
            End Using
        End Function

        Private Sub WriteIdentityCell(writer As BinaryWriter, cell As SpreadsheetCellValue)
            writer.Write(CInt(cell.Kind))
            Select Case cell.Kind
                Case SpreadsheetCellKind.Number : writer.Write(cell.NumberValue)
                Case SpreadsheetCellKind.Bool : writer.Write(cell.BooleanValue)
                Case SpreadsheetCellKind.Text : writer.Write(cell.TextValue)
            End Select
        End Sub

        Private NotInheritable Class FitRequest
            Private ReadOnly retired As New CancellationTokenSource()
            Private ReadOnly fit As Func(Of CancellationToken, Object)
            Private started As Task(Of Object)
            Private hostToken As CancellationToken
            Friend ReadOnly Id As String = Guid.NewGuid().ToString("N")
            Friend ReadOnly Identity As Byte()
            Friend ReadOnly Created As Long
            Friend Property Result As Object
            Friend Property Handle As String
            Friend Property Accepted As Boolean

            Friend Sub New(identity As Byte(), created As Long, fit As Func(Of CancellationToken, Object))
                Me.Identity = identity
                Me.Created = created
                Me.fit = fit
            End Sub

            Friend ReadOnly Property IsCancelled As Boolean
                Get
                    Return retired.IsCancellationRequested OrElse (Not Accepted AndAlso hostToken.IsCancellationRequested)
                End Get
            End Property

            Friend Function Start(token As CancellationToken) As Task(Of Object)
                SyncLock requestGate
                    If started IsNot Nothing Then Return started
                    hostToken = token
                    If IsCancelled Then Return Task.FromResult(Of Object)(ExcelError.ExcelErrorNA)
                    started = Task.Run(Of Object)(Function()
                        Using combined = CancellationTokenSource.CreateLinkedTokenSource(token, retired.Token)
                            Try
                                combined.Token.ThrowIfCancellationRequested()
                                Dim completion = Evaluate(Function() fit(combined.Token))
                                combined.Token.ThrowIfCancellationRequested()
                                SyncLock requestGate
                                    If IsCancelled Then Return ExcelError.ExcelErrorNA
                                    Result = completion
                                    Return Id
                                End SyncLock
                            Catch ex As OperationCanceledException
                                Return ExcelError.ExcelErrorNA
                            End Try
                        End Using
                    End Function)
                    Return started
                End SyncLock
            End Function

            Friend Sub Cancel()
                retired.Cancel()
                Result = Nothing
            End Sub
        End Class

        Private Function Query(operation As String, handle As Object, Optional choice As Object = Nothing,
                               Optional flags As Object = Nothing, Optional descriptors As Object = Nothing) As Object
            Return Evaluate(Function()
                Dim handleCell = Scalar(handle)
                Dim model = handleStore.Read(CallerScope(), If(handleCell.Kind = SpreadsheetCellKind.Text, handleCell.TextValue, Nothing))
                If model Is Nothing Then Return ExcelError.ExcelErrorNA
                If Not IsBlank(descriptors) Then Admit(descriptors, 66048, New WorksheetCellAllowance(InputLimit()), True)
                Dim answer = PcoaWorksheetContract.Project(model, operation, Scalar(choice), Scalar(flags), OptionalBlock(descriptors),
                                                            maximumCells:=OutputLimit())
                Return UdfSpillPreparation.NormalizeBlanks(answer)
            End Function)
        End Function

        Private Function InputLimit() As Long?
#If DEBUG Then
            If SimulatedInputLimit.HasValue Then Return SimulatedInputLimit
#End If
            Return WindowsWorksheetIo.Capture().Input.Maximum
        End Function

        Private Function OutputLimit() As Long?
#If DEBUG Then
            If SimulatedOutputLimit.HasValue Then Return SimulatedOutputLimit
#End If
            Return WindowsWorksheetIo.Publication().Maximum
        End Function

        Private Function CallerScope(Optional ByRef cell As String = Nothing) As String
#If DEBUG Then
            If SimulatedCallerScope IsNot Nothing Then
                cell = If(SimulatedCallerCell, "A1")
                Return SimulatedCallerScope
            End If
#End If
            Dim caller = TryCast(XlCall.Excel(XlCall.xlfCaller), ExcelReference)
            If caller Is Nothing Then Return Nothing
            Dim sheet = TryCast(XlCall.Excel(XlCall.xlSheetNm, caller), String)
            If String.IsNullOrEmpty(sheet) Then Return Nothing
            Dim ending = sheet.LastIndexOf("]"c)
            If ending < 1 Then Return Nothing
            Dim start = sheet.LastIndexOf("["c, ending)
            If start < 0 OrElse ending - start < 2 Then Return Nothing
            Dim app = TryCast(ExcelDnaUtil.Application, Application)
            If app Is Nothing Then Return Nothing
            Dim book = TryCast(app.Workbooks.Item(sheet.Substring(start + 1, ending - start - 1)), Workbook)
            If book Is Nothing Then Return Nothing
            If subscribedApplication Is Nothing Then
                Dim events = DirectCast(app, AppEvents_Event)
                AddHandler events.WorkbookBeforeClose, AddressOf CloseWorkbook
                subscribedApplication = events
            End If
            cell = FormattableString.Invariant($"{caller.SheetId.ToInt64()}:{caller.RowFirst}:{caller.ColumnFirst}:{caller.RowLast}:{caller.ColumnLast}")
            Return ExcelDnaOutputTargetAdapter.TargetIdentity(book)
        End Function

        Private Sub CloseWorkbook(book As Workbook, ByRef cancel As Boolean)
            Try
                RetireWorkbookScope(ExcelDnaOutputTargetAdapter.TargetIdentity(book))
            Catch ex As COMException
                SyncLock requestGate
                    For Each key In requests.Keys.ToArray()
                        Retire(key)
                    Next
                    handleStore.Clear()
                End SyncLock
            End Try
        End Sub

        Friend Sub RetireWorkbookScope(scope As String)
            SyncLock requestGate
                For Each key In requests.Keys.Where(Function(item) String.Equals(item.Item1, scope, StringComparison.Ordinal)).ToArray()
                    Retire(key)
                Next
                handleStore.Invalidate(scope)
            End SyncLock
        End Sub

        Private Function Evaluate(action As Func(Of Object)) As Object
            Try
                Return action()
            Catch ex As InputCellError
                Return ex.Value
            Catch ex As ArithmeticException
                Return ExcelError.ExcelErrorNum
            Catch ex As ArgumentException
                Return ExcelError.ExcelErrorValue
            Catch ex As XlCallException
                Return ExcelError.ExcelErrorNA
            Catch ex As COMException
                Return ExcelError.ExcelErrorNA
            End Try
        End Function

        Private Function OptionalBlock(value As Object) As SpreadsheetRangeData
            If IsBlank(value) Then Return Nothing
            Dim data = ReadBlock(value, Shape(value))
            If data.RowCount = 1 AndAlso data.ColumnCount = 1 AndAlso
                PcoaApplicationService.IsBlank(data.Rows(0)(0)) Then Return Nothing
            Return data
        End Function

        Private Function Shape(value As Object) As Tuple(Of Integer, Integer)
            Dim reference = TryCast(value, ExcelReference)
            If reference IsNot Nothing Then
                If reference.InnerReferences.Count <> 1 Then Throw New ArgumentException("Select one contiguous rectangle.")
                Return Tuple.Create(reference.RowLast - reference.RowFirst + 1, reference.ColumnLast - reference.ColumnFirst + 1)
            End If
            Dim array = TryCast(value, Object(,))
            Return If(array Is Nothing, Tuple.Create(1, 1), Tuple.Create(array.GetLength(0), array.GetLength(1)))
        End Function

        Private Function Admit(value As Object, maximum As Integer, allowance As WorksheetCellAllowance,
                               optionalInput As Boolean) As Tuple(Of Integer, Integer)
            If optionalInput AndAlso IsBlank(value) Then Return Nothing
            Dim extent = Shape(value)
            Dim rows = extent.Item1, columns = extent.Item2
            Dim count = CLng(rows) * columns
            If rows < 1 OrElse columns < 1 Then Throw New ArgumentException("Expected a nonempty worksheet block.")
            If count > maximum Then Throw New OverflowException("PCoA range exceeds its safety limit.")
            Dim reference = TryCast(value, ExcelReference)
            If reference IsNot Nothing Then
                Dim sheet = reference.SheetId.ToInt64().ToString(CultureInfo.InvariantCulture)
                Dim admitted = allowance.AdmitRectangle("formula", sheet, rows,
                    Enumerable.Range(reference.ColumnFirst + 1, columns).ToArray(),
                    Enumerable.Repeat(reference.RowFirst + 1, columns).ToArray())
                If admitted.WasTruncated Then Throw New OverflowException("PCoA input exceeds the worksheet allowance.")
            Else
                If allowance.Remaining.HasValue AndAlso count > allowance.Remaining.Value Then
                    Throw New OverflowException("PCoA input exceeds the worksheet allowance.")
                End If
                allowance.Consume(count)
            End If
            Return extent
        End Function

        Private Function ReadBlock(value As Object, extent As Tuple(Of Integer, Integer)) As SpreadsheetRangeData
            Dim reference = TryCast(value, ExcelReference)
            Dim rows = extent.Item1, columns = extent.Item2
            If reference IsNot Nothing Then
#If DEBUG Then
                value = If(SimulatedReferenceReader Is Nothing, reference.GetValue(), SimulatedReferenceReader(reference))
#Else
                value = reference.GetValue()
#End If
            End If
            Dim values = TryCast(value, Object(,))
            If values Is Nothing AndAlso rows = 1 AndAlso columns = 1 Then values = New Object(,) {{value}}
            If values Is Nothing OrElse values.GetLength(0) <> rows OrElse values.GetLength(1) <> columns Then
                Throw New ArgumentException("The selected reference changed during acquisition.")
            End If
            Dim result As New SpreadsheetRangeData With {.RowCount = rows, .ColumnCount = columns,
                .StartRow = If(reference Is Nothing, 0, reference.RowFirst + 1),
                .StartColumn = If(reference Is Nothing, 0, reference.ColumnFirst + 1),
                .WorksheetId = If(reference Is Nothing, "", reference.SheetId.ToInt64().ToString(CultureInfo.InvariantCulture))}
            For i = 0 To rows - 1
                Dim row As New List(Of SpreadsheetCellValue)(columns)
                For j = 0 To columns - 1
                    row.Add(Scalar(values(i + values.GetLowerBound(0), j + values.GetLowerBound(1))))
                Next
                result.Rows.Add(row)
            Next
            PcoaApplicationService.CheckBlock(result)
            Return result
        End Function

        Private Function IsBlank(value As Object) As Boolean
            Return value Is Nothing OrElse TypeOf value Is ExcelEmpty OrElse TypeOf value Is ExcelMissing OrElse
                   (TypeOf value Is String AndAlso String.IsNullOrEmpty(DirectCast(value, String)))
        End Function

        Private Function Scalar(value As Object) As SpreadsheetCellValue
            If IsBlank(value) Then Return SpreadsheetCellValue.BlankCell()
            If TypeOf value Is ExcelError Then Throw New InputCellError(DirectCast(value, ExcelError))
            If TypeOf value Is String Then Return SpreadsheetCellValue.TextCell(DirectCast(value, String))
            If TypeOf value Is Boolean Then Return SpreadsheetCellValue.BooleanCell(DirectCast(value, Boolean))
            If UdfCellConversion.IsNumericTypeCode(Type.GetTypeCode(value.GetType())) Then
                Return SpreadsheetCellValue.NumberCell(Convert.ToDouble(value, Globalization.CultureInfo.InvariantCulture))
            End If
            Throw New ArgumentException("Expected a worksheet scalar.")
        End Function

        Private NotInheritable Class InputCellError
            Inherits Exception
            Friend ReadOnly Property Value As ExcelError
            Friend Sub New(value As ExcelError)
                Me.Value = value
            End Sub
        End Class
    End Module
End Namespace
