Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

''' <summary>Column choices in a verified capture. Reference is X and test is Y.</summary>
Public NotInheritable Class AgreementPairRoles
    Public Sub New(referenceColumn As Integer, testColumn As Integer, Optional keyColumn As Integer? = Nothing,
                   Optional referenceSdColumn As Integer? = Nothing, Optional testSdColumn As Integer? = Nothing)
        Me.ReferenceColumn = referenceColumn
        Me.TestColumn = testColumn
        Me.KeyColumn = keyColumn
        Me.ReferenceSdColumn = referenceSdColumn
        Me.TestSdColumn = testSdColumn
    End Sub

    Public ReadOnly Property ReferenceColumn As Integer
    Public ReadOnly Property TestColumn As Integer
    Public ReadOnly Property KeyColumn As Integer?
    Public ReadOnly Property ReferenceSdColumn As Integer?
    Public ReadOnly Property TestSdColumn As Integer?

    Friend Function Columns() As Integer()
        Return New Integer?() {ReferenceColumn, TestColumn, KeyColumn, ReferenceSdColumn, TestSdColumn}.
            Where(Function(column) column.HasValue).Select(Function(column) column.Value).ToArray()
    End Function
End Class

Public NotInheritable Class AgreementCell
    Friend Sub New(origin As SpreadsheetTransportCoordinate, raw As SpreadsheetCellValue, value As Object)
        Me.Origin = origin
        If origin IsNot Nothing Then
            Me.Raw = New SpreadsheetFrameCell(raw, origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
        End If
        Me.Value = value
    End Sub

    Public ReadOnly Property Origin As SpreadsheetTransportCoordinate
    Public ReadOnly Property Raw As SpreadsheetFrameCell
    ''' <summary>Evaluated primitive value. Nothing for a cell outside the admitted pair.</summary>
    Public ReadOnly Property Value As Object
End Class

Public NotInheritable Class AgreementPairRecord
    Friend Sub New(captureOrdinal As Integer, pairIndex As Integer?, reference As AgreementCell, test As AgreementCell,
                   key As AgreementCell, referenceSd As AgreementCell, testSd As AgreementCell, exclusion As String,
                   Optional legacyWorksheetRow As Integer = 0)
        Me.CaptureOrdinal = captureOrdinal
        Me.PairIndex = pairIndex
        Me.Reference = reference
        Me.Test = test
        Me.Key = key
        Me.ReferenceSd = referenceSd
        Me.TestSd = testSd
        Me.Exclusion = exclusion
        Me.LegacyWorksheetRow = legacyWorksheetRow
    End Sub

    Public ReadOnly Property CaptureOrdinal As Integer
    Public ReadOnly Property PairIndex As Integer?
    Public ReadOnly Property Reference As AgreementCell
    Public ReadOnly Property Test As AgreementCell
    Public ReadOnly Property Key As AgreementCell
    Public ReadOnly Property ReferenceSd As AgreementCell
    Public ReadOnly Property TestSd As AgreementCell
    Public ReadOnly Property Exclusion As String
    Public ReadOnly Property LegacyWorksheetRow As Integer
End Class

Friend NotInheritable Class LegacyAgreementCapture
    Private ReadOnly frame As SpreadsheetTransportFrame
    Private ReadOnly rows As Integer()
    Private ReadOnly names As String()
    Private ReadOnly importedValues As Object(,)
    Private ReadOnly evaluatedValues As Object(,)
    Private ReadOnly capturedRoles As AgreementPairRoles
    Private ReadOnly numeric As Boolean
    Private ReadOnly header As Boolean
    Private ReadOnly operation As Object

    Friend Sub New(frame As SpreadsheetTransportFrame, rows As Integer(), names As String(), values As Object(,),
                   evaluated As Object(,), roles As AgreementPairRoles, numeric As Boolean, header As Boolean,
                   Optional operation As Object = Nothing)
        If names Is Nothing OrElse values Is Nothing OrElse evaluated Is Nothing OrElse roles Is Nothing OrElse
           names.Length <> values.GetLength(1) OrElse evaluated.GetLength(1) <> values.GetLength(1) OrElse
           evaluated.GetLength(0) <> values.GetLength(0) OrElse
           (rows IsNot Nothing AndAlso (rows.Length <> values.GetLength(0) OrElse rows.Any(Function(row) row < 1) OrElse rows.Distinct().Count() <> rows.Length)) Then
            Throw New ArgumentException("The imported agreement matrix and its source axis disagree.")
        End If
        Dim columns = roles.Columns()
        If columns.Length <> names.Length OrElse columns.Distinct().Count() <> columns.Length OrElse
           columns.Any(Function(column) column < 0 OrElse column >= names.Length) Then Throw ChangedCapture()
        If frame IsNot Nothing AndAlso (rows Is Nothing OrElse frame.Data.ColumnCount <> names.Length OrElse
           Not New HashSet(Of Integer)(frame.RowIds).IsSupersetOf(rows)) Then Throw New ArgumentException("The imported agreement axis does not belong to its physical capture.")
        Me.frame = frame
        Me.rows = If(rows Is Nothing, Nothing, DirectCast(rows.Clone(), Integer()))
        Me.names = DirectCast(names.Clone(), String())
        importedValues = DirectCast(values.Clone(), Object(,))
        evaluatedValues = DirectCast(evaluated.Clone(), Object(,))
        capturedRoles = roles
        Me.numeric = numeric
        Me.header = header
        Me.operation = operation
    End Sub

    Friend Function Bind(current As Object(,), labels As String(), roles As AgreementPairRoles, numeric As Boolean,
                         reference As Object(), test As Object(), Optional keys As Object() = Nothing) As PreparedAgreementPairs
        If current Is Nothing OrElse current.GetLength(0) <> importedValues.GetLength(0) OrElse current.GetLength(1) <> importedValues.GetLength(1) OrElse
           labels Is Nothing OrElse Not labels.SequenceEqual(names, StringComparer.Ordinal) OrElse
           roles Is Nothing OrElse roles.ReferenceColumn <> capturedRoles.ReferenceColumn OrElse roles.TestColumn <> capturedRoles.TestColumn OrElse
           Not Nullable.Equals(roles.KeyColumn, capturedRoles.KeyColumn) OrElse roles.ReferenceSdColumn.HasValue OrElse roles.TestSdColumn.HasValue OrElse
           numeric <> Me.numeric OrElse reference Is Nothing OrElse test Is Nothing OrElse
           reference.Length <> current.GetLength(0) OrElse test.Length <> reference.Length OrElse
           (keys IsNot Nothing) <> capturedRoles.KeyColumn.HasValue OrElse
           (keys IsNot Nothing AndAlso keys.Length <> reference.Length) Then Throw ChangedCapture()
        For row = 0 To current.GetLength(0) - 1
            For column = 0 To current.GetLength(1) - 1
                If Not SamePrimitive(current(row, column), importedValues(row, column)) Then Throw ChangedCapture()
            Next
            If Not SamePrimitive(reference(row), evaluatedValues(row, capturedRoles.ReferenceColumn)) OrElse
               Not SamePrimitive(test(row), evaluatedValues(row, capturedRoles.TestColumn)) OrElse
               (keys IsNot Nothing AndAlso Not SamePrimitive(keys(row), evaluatedValues(row, capturedRoles.KeyColumn.Value))) Then
                Throw ChangedCapture()
            End If
        Next

        Dim admitted As New List(Of AgreementPairRecord)
        Dim raw = If(frame Is Nothing, Nothing, frame.Data)
        Dim selected = If(rows Is Nothing, Nothing, rows.Select(Function(row, index) (row, index)).ToDictionary(Function(p) p.row, Function(p) p.index))
        If frame Is Nothing Then
            For i = 0 To reference.Length - 1
                admitted.Add(MakePair(i + 1, i, 0, roles, Nothing, reference(i), test(i), If(keys Is Nothing, Nothing, keys(i)),
                    If(rows Is Nothing, 0, rows(i)), numeric))
            Next
        Else
            Dim seen = 0
            For row = If(header, 1, 0) To raw.RowCount - 1
                Dim physical = frame.RowIds(row)
                Dim index As Integer
                If selected.TryGetValue(physical, index) Then
                    If index <> seen Then Throw ChangedCapture()
                    admitted.Add(MakePair(row + 1, index, row, roles, raw, reference(index), test(index),
                        If(keys Is Nothing, Nothing, keys(index)), physical, numeric))
                    seen += 1
                Else
                    admitted.Add(MakePair(row + 1, Nothing, row, roles, raw, Nothing, Nothing, Nothing, physical, numeric))
                End If
            Next
            If seen <> reference.Length Then Throw ChangedCapture()
        End If
        Dim validation As New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Return New PreparedAgreementPairs(frame, capturedRoles, numeric, names(roles.ReferenceColumn), names(roles.TestColumn), header,
            SpreadsheetIncompleteObservationPolicy.Skip, UnexpectedNumericCellPolicy.Error, admitted, validation, Array.Empty(Of SpreadsheetValidationIssue)(),
            operation, If(capturedRoles.KeyColumn.HasValue, names(capturedRoles.KeyColumn.Value), Nothing))
    End Function

    Private Function MakePair(ordinal As Integer, index As Integer?, rawRow As Integer, roles As AgreementPairRoles,
                              raw As SpreadsheetRangeData, reference As Object, test As Object, key As Object,
                              worksheetRow As Integer, numeric As Boolean) As AgreementPairRecord
        If index.HasValue Then
            If numeric AndAlso (Not TypeOf reference Is Double OrElse Not TypeOf test Is Double) Then Throw ChangedCapture()
            If Not IsImmutableValue(reference) OrElse Not IsImmutableValue(test) OrElse Not IsImmutableValue(key) Then Throw ChangedCapture()
        End If
        Dim first = If(frame Is Nothing, New AgreementCell(Nothing, Nothing, reference),
            AgreementPairPreparation.SourceCell(frame, raw, rawRow, roles.ReferenceColumn, reference))
        Dim second = If(frame Is Nothing, New AgreementCell(Nothing, Nothing, test),
            AgreementPairPreparation.SourceCell(frame, raw, rawRow, roles.TestColumn, test))
        Dim identifier As AgreementCell = Nothing
        If roles.KeyColumn.HasValue Then identifier = If(frame Is Nothing, New AgreementCell(Nothing, Nothing, key),
            AgreementPairPreparation.SourceCell(frame, raw, rawRow, roles.KeyColumn.Value, key))
        Return New AgreementPairRecord(ordinal, index, first, second, identifier, Nothing, Nothing,
            If(index.HasValue, Nothing, "native-exclusion"), worksheetRow)
    End Function

    Private Shared Function IsImmutableValue(value As Object) As Boolean
        Return value Is Nothing OrElse Convert.IsDBNull(value) OrElse TypeOf value Is String OrElse TypeOf value Is Boolean OrElse
               TypeOf value Is Double OrElse TypeOf value Is Single OrElse TypeOf value Is Integer OrElse TypeOf value Is Long OrElse
               TypeOf value Is Short OrElse TypeOf value Is Byte OrElse TypeOf value Is Decimal OrElse TypeOf value Is DateTime
    End Function

    Friend Shared Function SamePrimitive(current As Object, captured As Object) As Boolean
        If current Is Nothing OrElse captured Is Nothing Then Return current Is Nothing AndAlso captured Is Nothing
        If current.GetType() IsNot captured.GetType() Then Return False
        If TypeOf current Is Double Then Return BitConverter.DoubleToInt64Bits(CDbl(current)) = BitConverter.DoubleToInt64Bits(CDbl(captured))
        If TypeOf current Is Single Then Return BitConverter.ToInt32(BitConverter.GetBytes(CSng(current)), 0) = BitConverter.ToInt32(BitConverter.GetBytes(CSng(captured)), 0)
        Return IsImmutableValue(current) AndAlso current.Equals(captured)
    End Function

    Private Shared Function ChangedCapture() As ArgumentException
        Return New ArgumentException("The native agreement input no longer matches the imported values, labels or source axis.")
    End Function
End Class

''' <summary>One separate SD role acquired and evaluated by the same native operation as X/Y.</summary>
Friend NotInheritable Class LegacyAgreementStandardDeviations
    Friend Sub New(operation As Object, isReference As Boolean, rows As Integer(), cells As AgreementCell())
        Me.Operation = operation
        Me.IsReference = isReference
        Me.Rows = Array.AsReadOnly(DirectCast(rows.Clone(), Integer()))
        Me.Cells = Array.AsReadOnly(DirectCast(cells.Clone(), AgreementCell()))
    End Sub

    Friend ReadOnly Property Operation As Object
    Friend ReadOnly Property IsReference As Boolean
    Friend ReadOnly Property Rows As IReadOnlyList(Of Integer)
    Friend ReadOnly Property Cells As IReadOnlyList(Of AgreementCell)

    Friend Function Values() As Double()
        Return Cells.Select(Function(cell) DirectCast(cell.Value, Double)).ToArray()
    End Function
End Class

Public NotInheritable Class PreparedAgreementPairs
    Inherits SpreadsheetAnalysisInput

    Private ReadOnly nativeOperation As Object

    Friend Sub New(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles, numeric As Boolean, firstName As String,
                   secondName As String, header As Boolean, missing As SpreadsheetIncompleteObservationPolicy,
                   unexpected As UnexpectedNumericCellPolicy, records As IEnumerable(Of AgreementPairRecord),
                   validation As SpreadsheetValidationReport, skipped As IEnumerable(Of SpreadsheetValidationIssue),
                   Optional nativeOperation As Object = Nothing, Optional keyName As String = Nothing)
        Transport = frame
        Me.Roles = roles
        IsNumeric = numeric
        ReferenceName = firstName
        TestName = secondName
        HasHeader = header
        Me.Missing = missing
        UnexpectedCells = unexpected
        Me.Records = Array.AsReadOnly(records.ToArray())
        Pairs = Array.AsReadOnly(Me.Records.Where(Function(record) record.PairIndex.HasValue).ToArray())
        Me.Validation = validation
        Me.nativeOperation = nativeOperation
        Me.KeyName = keyName
        SkippedObservationCount = skipped.Count()
        SkippedDetails = Array.AsReadOnly(skipped.Take(100).ToArray())
    End Sub

    Public ReadOnly Property Transport As SpreadsheetTransportFrame
    Public ReadOnly Property Roles As AgreementPairRoles
    Public ReadOnly Property IsNumeric As Boolean
    Public ReadOnly Property ReferenceName As String
    Public ReadOnly Property TestName As String
    Public ReadOnly Property KeyName As String
    Public ReadOnly Property HasHeader As Boolean
    Public ReadOnly Property Missing As SpreadsheetIncompleteObservationPolicy
    Public ReadOnly Property UnexpectedCells As UnexpectedNumericCellPolicy
    Public ReadOnly Property Records As IReadOnlyList(Of AgreementPairRecord)
    Public ReadOnly Property Pairs As IReadOnlyList(Of AgreementPairRecord)
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property SkippedObservationCount As Integer
    Public ReadOnly Property SkippedDetails As IReadOnlyList(Of SpreadsheetValidationIssue)
    Public ReadOnly Property SkippedDetailsTruncated As Boolean
        Get
            Return SkippedDetails.Count < SkippedObservationCount
        End Get
    End Property

    Friend Sub VerifyNativeOperation(operation As Object)
        If operation Is Nothing OrElse Not Object.ReferenceEquals(nativeOperation, operation) Then
            Throw New ArgumentException("The pointwise SD source must be acquired in the same operation as the native pairs.")
        End If
    End Sub

    Friend Function WithNativeStandardDeviations(reference As LegacyAgreementStandardDeviations, test As LegacyAgreementStandardDeviations) As PreparedAgreementPairs
        If reference Is Nothing OrElse test Is Nothing OrElse Not reference.IsReference OrElse test.IsReference OrElse
           reference.Cells.Count <> Pairs.Count OrElse test.Cells.Count <> Pairs.Count OrElse
           reference.Rows.Count <> Pairs.Count OrElse test.Rows.Count <> Pairs.Count Then
            Throw New ArgumentException("The pointwise SD source vectors do not match the admitted native pairs.")
        End If
        VerifyNativeOperation(reference.Operation)
        VerifyNativeOperation(test.Operation)
        For index = 0 To Pairs.Count - 1
            Dim pair = Pairs(index)
            If reference.Rows(index) <> pair.LegacyWorksheetRow OrElse test.Rows(index) <> pair.LegacyWorksheetRow Then
                Throw New ArgumentException("A pointwise SD does not belong to its pair's worksheet row.")
            End If
            VerifySideOrigin(pair.Reference.Origin, reference.Cells(index).Origin)
            VerifySideOrigin(pair.Test.Origin, test.Cells(index).Origin)
        Next
        Dim updated = Records.Select(Function(pair) If(Not pair.PairIndex.HasValue, pair,
            New AgreementPairRecord(pair.CaptureOrdinal, pair.PairIndex, pair.Reference, pair.Test, pair.Key,
                reference.Cells(pair.PairIndex.Value), test.Cells(pair.PairIndex.Value), pair.Exclusion, pair.LegacyWorksheetRow)))
        Return New PreparedAgreementPairs(Transport, Roles, IsNumeric, ReferenceName, TestName, HasHeader, Missing,
            UnexpectedCells, updated, Validation, SkippedDetails, nativeOperation, KeyName)
    End Function

    Private Shared Sub VerifySideOrigin(pair As SpreadsheetTransportCoordinate, auxiliary As SpreadsheetTransportCoordinate)
        If pair Is Nothing OrElse auxiliary Is Nothing Then Return
        If pair.WorksheetRow <> auxiliary.WorksheetRow OrElse pair.WorkbookId <> auxiliary.WorkbookId OrElse
           pair.WorkbookName <> auxiliary.WorkbookName OrElse pair.WorksheetId <> auxiliary.WorksheetId OrElse pair.WorksheetName <> auxiliary.WorksheetName Then
            Throw New ArgumentException("A pointwise SD does not belong to its pair's worksheet row.")
        End If
    End Sub
End Class

Public NotInheritable Class AgreementPairPreparation
    Private Sub New()
    End Sub

    Public Shared Function PrepareNumeric(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                          header As SpreadsheetHeaderMode, missing As SpreadsheetIncompleteObservationPolicy,
                                          Optional unexpected As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error,
                                          Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                          Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Prepare(frame, roles, header, missing, True, unexpected, cellPolicy, cancellation)
    End Function

    Public Shared Function PreparePointwiseDeming(frame As SpreadsheetTransportFrame, header As SpreadsheetHeaderMode,
                                                  unexpected As UnexpectedNumericCellPolicy,
                                                  Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Prepare(frame, New AgreementPairRoles(0, 1, referenceSdColumn:=2, testSdColumn:=3),
                       header, SpreadsheetIncompleteObservationPolicy.Skip, True, unexpected, Nothing, cancellation,
                       validateAuxiliaryHeaders:=False)
    End Function

    Public Shared Function PrepareRaters(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                         header As SpreadsheetHeaderMode, missing As SpreadsheetIncompleteObservationPolicy,
                                         Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                         Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Prepare(frame, roles, header, missing, False, UnexpectedNumericCellPolicy.Error, cellPolicy, cancellation)
    End Function

    ''' <summary>Passing–Bablok uses complete physical rows across both measurements and the optional group.</summary>
    Public Shared Function PreparePassingBablok(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                                header As SpreadsheetHeaderMode, unexpected As UnexpectedNumericCellPolicy,
                                                Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                                Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Prepare(frame, roles, header, SpreadsheetIncompleteObservationPolicy.Skip, True, unexpected, cellPolicy, cancellation,
                       skipMissingKey:=True)
    End Function

    Public Shared Function PrepareBlandAltman(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                             header As SpreadsheetHeaderMode, unexpected As UnexpectedNumericCellPolicy,
                                             Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Prepare(frame, roles, header, SpreadsheetIncompleteObservationPolicy.Skip, True, unexpected, Nothing,
                       cancellation, skipMissingKey:=True, keyLabel:="subject ID")
    End Function

    ''' <summary>Bind the optional subject role only when the requested analysis uses it.</summary>
    Public Shared Function PrepareBlandAltman(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                             header As SpreadsheetHeaderMode, unexpected As UnexpectedNumericCellPolicy,
                                             mode As Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode,
                                             cancellation As CancellationToken) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        If mode = Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.SimplePairs AndAlso roles IsNot Nothing Then
            roles = New AgreementPairRoles(roles.ReferenceColumn, roles.TestColumn)
        End If
        Return PrepareBlandAltman(frame, roles, header, unexpected, cancellation)
    End Function

    Private Shared Function Prepare(frame As SpreadsheetTransportFrame, roles As AgreementPairRoles,
                                    header As SpreadsheetHeaderMode, missing As SpreadsheetIncompleteObservationPolicy,
                                    numeric As Boolean, unexpected As UnexpectedNumericCellPolicy, cellPolicy As SpreadsheetCellPolicyOptions,
                                    cancellation As CancellationToken,
                                    Optional skipMissingKey As Boolean = False,
                                    Optional validateAuxiliaryHeaders As Boolean = True,
                                    Optional keyLabel As String = "Group") As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        cancellation.ThrowIfCancellationRequested()
        Dim issues As New List(Of SpreadsheetValidationIssue)
        If frame Is Nothing OrElse roles Is Nothing Then Return Refuse("agreement.capture", "A verified selection and explicit agreement roles are required.")
        If Not [Enum].IsDefined(GetType(SpreadsheetHeaderMode), header) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), missing) OrElse
           Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpected) Then Return Refuse("agreement.options", "Unknown agreement input option.")
        Dim raw = frame.Data
        If CLng(raw.RowCount) * raw.ColumnCount > 10000 Then Return Refuse("agreement.cell-budget", "The agreement capture exceeds 10000 cells.")
        Dim columns = roles.Columns()
        If columns.Any(Function(column) column < 0 OrElse column >= raw.ColumnCount) OrElse
           columns.Distinct().Count() <> columns.Length OrElse roles.ReferenceSdColumn.HasValue <> roles.TestSdColumn.HasValue OrElse
           (Not numeric AndAlso columns.Length <> 2) Then Return Refuse("agreement.roles", "Agreement roles must be distinct captured columns and pointwise SDs require both columns.")
        Dim structural = ValidateCells(frame, raw, cancellation)
        If structural.Count <> 0 Then Return Finish(Nothing, structural)

        Dim policy = CopyPolicy(cellPolicy)
        Dim admission As New UnexpectedNumericObservationAdmission(unexpected)
        Dim admitted As New Dictionary(Of Integer, (Reference As Object, Test As Object))
        Dim hasHeader As Boolean
        Dim firstName As String
        Dim secondName As String
        If numeric Then
            Dim parsed = PairedBlockInputPolicy.ParsePairs(raw, New SpreadsheetPairedParseOptions With {
                .FirstIndex = roles.ReferenceColumn, .SecondIndex = roles.TestColumn, .Header = header, .Missing = missing,
                .CellPolicy = policy, .MinimumPairs = 2}, Nothing, admission, True, cancellation)
            issues.AddRange(parsed.Validation.Issues.Select(Function(issue) MapIssue(frame, issue)))
            If Not parsed.Success Then Return Finish(Nothing, issues)
            hasHeader = parsed.Data.HasHeader.Value
            firstName = parsed.Data.FirstName
            secondName = parsed.Data.SecondName
            For Each pair In parsed.Data.Pairs
                admitted.Add(pair.First.SelectedRow - 1, (pair.First.Value, pair.Second.Value))
            Next
        Else
            If header = SpreadsheetHeaderMode.Auto Then Return Refuse("header.ambiguous", "Rater headers require an explicit choice.")
            hasHeader = header = SpreadsheetHeaderMode.Required
            firstName = ReadRaterHeader(frame, raw, roles.ReferenceColumn, hasHeader, "Rater 1", issues)
            secondName = ReadRaterHeader(frame, raw, roles.TestColumn, hasHeader, "Rater 2", issues)
            If issues.Count <> 0 Then Return Finish(Nothing, issues)
            For row = If(hasHeader, 1, 0) To raw.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                Dim reference As SpreadsheetCategoryValue = Nothing
                Dim test As SpreadsheetCategoryValue = Nothing
                Dim firstMissing As Boolean, secondMissing As Boolean
                Dim firstOk = RectangularCategoricalParsers.ReadCategory(raw, row, roles.ReferenceColumn, policy, False, issues, reference, firstMissing)
                Dim secondOk = RectangularCategoricalParsers.ReadCategory(raw, row, roles.TestColumn, policy, False, issues, test, secondMissing)
                If Not firstOk OrElse Not secondOk Then Continue For
                If firstMissing OrElse secondMissing Then
                    Dim severity = If(missing = SpreadsheetIncompleteObservationPolicy.Reject, SpreadsheetValidationSeverity.Error, SpreadsheetValidationSeverity.Warning)
                    Dim column = If(firstMissing, roles.ReferenceColumn, roles.TestColumn)
                    issues.Add(New SpreadsheetValidationIssue("agreement.rater-incomplete", severity, "Both ratings are required for an admitted pair.", "ratings", row + 1, column + 1))
                Else
                    admitted.Add(row, (Primitive(reference), Primitive(test)))
                End If
            Next
            issues = issues.Select(Function(issue) MapIssue(frame, issue)).ToList()
            If admitted.Count < 2 Then issues.Add(Problem("agreement.too-few", "At least two complete rater pairs are required."))
        End If

        Dim skipByRow As New HashSet(Of Integer)(admission.SkippedObservations.Select(Function(issue) issue.SelectedRow - 1))
        Dim records As New List(Of AgreementPairRecord)
        Dim pairIndex As Integer = 0
        If hasHeader AndAlso validateAuxiliaryHeaders Then
            For Each column In columns.Skip(2)
                ReadRaterHeader(frame, raw, column, True, Nothing, issues)
            Next
        End If
        For row = If(hasHeader, 1, 0) To raw.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim values As (Reference As Object, Test As Object) = (Nothing, Nothing)
            Dim keep = admitted.TryGetValue(row, values)
            Dim missingKey = skipMissingKey AndAlso roles.KeyColumn.HasValue AndAlso IsMissingKey(raw.Rows(row)(roles.KeyColumn.Value))
            If keep AndAlso missingKey Then
                keep = False
                issues.Add(MapIssue(frame, New SpreadsheetValidationIssue("agreement.group-missing", SpreadsheetValidationSeverity.Warning,
                    If(keyLabel = "Group", "The matched worksheet row was excluded because its selected group cell is missing.",
                       "The matched worksheet row was excluded because its subject ID is missing."), "roles.key", row + 1, roles.KeyColumn.Value + 1)))
            End If
            Dim requireKey = keep OrElse (Not skipMissingKey AndAlso
                (HasCell(raw.Rows(row)(roles.ReferenceColumn)) OrElse HasCell(raw.Rows(row)(roles.TestColumn))))
            Dim key = ReadAuxiliary(frame, raw, row, roles.KeyColumn, requireKey, False, issues)
            Dim xSd = ReadAuxiliary(frame, raw, row, roles.ReferenceSdColumn, keep, True, issues)
            Dim ySd = ReadAuxiliary(frame, raw, row, roles.TestSdColumn, keep, True, issues)
            Dim reason = If(keep, Nothing, If(missingKey, "missing-group", If(skipByRow.Contains(row), "unexpected-observation", "incomplete-pair")))
            records.Add(New AgreementPairRecord(row + 1, If(keep, CType(pairIndex, Integer?), Nothing),
                SourceCell(frame, raw, row, roles.ReferenceColumn, values.Reference),
                SourceCell(frame, raw, row, roles.TestColumn, values.Test), key, xSd, ySd, reason))
            If keep Then pairIndex += 1
        Next
        If skipMissingKey AndAlso pairIndex < 2 Then
            issues.Add(Problem("agreement.too-few", If(keyLabel = "Group", "At least two complete measurement rows with their selected group values are required.",
                If(pairIndex = 0, "The selected subject range has no usable IDs on complete pairs. Supply aligned IDs or choose Simple.",
                    "At least two complete measurement rows with subject IDs are required."))))
        End If
        Dim skipped = admission.SkippedObservations.Select(Function(issue) MapIssue(frame, issue)).ToArray()
        If unexpected = UnexpectedNumericCellPolicy.Warn AndAlso skipped.Length > 0 Then
            issues.Add(New SpreadsheetValidationIssue("agreement.observations-skipped", SpreadsheetValidationSeverity.Warning,
                "Unexpected numeric observation cells were ignored. See the skipped observation count and source details.", "observations"))
        End If
        Dim report As New SpreadsheetValidationReport(issues)
        If report.HasErrors Then Return New SpreadsheetTypedParseResult(Of PreparedAgreementPairs)(Nothing, report)
        Dim keyName = If(skipMissingKey AndAlso roles.KeyColumn.HasValue,
            If(hasHeader, raw.Rows(0)(roles.KeyColumn.Value).TextValue, keyLabel), Nothing)
        Return New SpreadsheetTypedParseResult(Of PreparedAgreementPairs)(New PreparedAgreementPairs(frame, roles, numeric, firstName, secondName,
                    hasHeader, missing, unexpected, records, report, skipped, keyName:=keyName), report)
    End Function

    Public Shared Function FromNumericArrays(reference As Double(), test As Double(), referenceName As String, testName As String,
                                             Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        cancellation.ThrowIfCancellationRequested()
        If reference Is Nothing OrElse test Is Nothing OrElse reference.Length <> test.Length OrElse reference.Length < 2 Then
            Return Refuse("agreement.array-shape", "Two finite positional arrays of equal length with at least two observations are required.")
        End If
        Dim x = DirectCast(reference.Clone(), Double())
        Dim y = DirectCast(test.Clone(), Double())
        Dim records As New List(Of AgreementPairRecord)(x.Length)
        For i = 0 To x.Length - 1
            cancellation.ThrowIfCancellationRequested()
            If Not Finite(x(i)) OrElse Not Finite(y(i)) Then Return Refuse("agreement.nonfinite", "A positional pair contains a nonfinite numeric value.")
            records.Add(New AgreementPairRecord(i + 1, i, New AgreementCell(Nothing, Nothing, x(i)),
                New AgreementCell(Nothing, Nothing, y(i)), Nothing, Nothing, Nothing, Nothing))
        Next
        Dim report As New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)())
        Return New SpreadsheetTypedParseResult(Of PreparedAgreementPairs)(New PreparedAgreementPairs(Nothing, Nothing, True, referenceName,
                    testName, False, SpreadsheetIncompleteObservationPolicy.Reject, UnexpectedNumericCellPolicy.Error,
                    records, report, Array.Empty(Of SpreadsheetValidationIssue)()), report)
    End Function

    Friend Shared Function ValidateCells(frame As SpreadsheetTransportFrame, raw As SpreadsheetRangeData,
                                         cancellation As CancellationToken) As List(Of SpreadsheetValidationIssue)
        Dim issues As New List(Of SpreadsheetValidationIssue)
        Dim areas = frame.Areas
        For i = 0 To areas.Count - 1
            Dim area = areas(i)
            Dim physicalRows = frame.AreaSourceRows(i)
            If physicalRows.Count <> area.RowCount OrElse
               (area.StartRow > 0 AndAlso physicalRows(0) <> area.StartRow) OrElse
               (physicalRows.Any(Function(rowId) rowId > 0) AndAlso (physicalRows.Any(Function(rowId) rowId <= 0) OrElse
               physicalRows.Zip(physicalRows.Skip(1), Function(a, b) a < b).Any(Function(ordered) Not ordered))) Then
                issues.Add(Problem("agreement.row-map", "The source row map conflicts with the original selected order or origin."))
                Return issues
            End If
            For row = 0 To area.RowCount - 1
                cancellation.ThrowIfCancellationRequested()
                For column = 0 To area.ColumnCount - 1
                    Dim cell = area.Rows(row)(column)
                    If cell IsNot Nothing AndAlso (Not [Enum].IsDefined(GetType(SpreadsheetCellKind), cell.Kind) OrElse
                       (cell.Kind = SpreadsheetCellKind.Number AndAlso Not Finite(cell.NumberValue))) Then
                        Dim physicalRow = frame.AreaSourceRows(i)(row)
                        issues.Add(New SpreadsheetValidationIssue("cell.invalid-value", SpreadsheetValidationSeverity.Error,
                            "Unknown cell kind or nonfinite numeric transport.", "capture", row + 1, column + 1,
                            physicalRow, If(area.StartColumn > 0, area.StartColumn + column, 0)))
                    End If
                Next
            Next
        Next
        For row = 0 To raw.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            For column = 0 To raw.ColumnCount - 1
                Dim source = frame.SourceAt(row, column)
                If source Is Nothing Then
                    If raw.Rows(row)(column) Is Nothing Then Continue For
                    issues.Add(Problem("agreement.source-map", "An uncovered companion cell cannot contain a captured value."))
                    Return issues
                End If
                Dim area = areas(source.AreaIndex)
                Dim expected = area.Rows(source.SelectedRow - 1)(source.SelectedColumn - 1)
                If frame.AreaSourceRows(source.AreaIndex)(source.SelectedRow - 1) <> source.WorksheetRow OrElse
                   Not SameRawCell(raw.Rows(row)(column), expected) Then
                    issues.Add(Problem("agreement.source-map", "An agreement cell does not match its original area and selected identity."))
                    Return issues
                End If
            Next
        Next
        Return issues
    End Function

    Private Shared Function SameRawCell(current As SpreadsheetCellValue, original As SpreadsheetCellValue) As Boolean
        If current Is Nothing OrElse original Is Nothing Then Return current Is Nothing AndAlso original Is Nothing
        Return current.Kind = original.Kind AndAlso current.BooleanValue = original.BooleanValue AndAlso
            BitConverter.DoubleToInt64Bits(current.NumberValue) = BitConverter.DoubleToInt64Bits(original.NumberValue) AndAlso
            String.Equals(current.TextValue, original.TextValue, StringComparison.Ordinal) AndAlso
            String.Equals(current.NativeErrorCode, original.NativeErrorCode, StringComparison.Ordinal) AndAlso
            String.Equals(current.NumberFormat, original.NumberFormat, StringComparison.Ordinal)
    End Function

    Private Shared Function ReadRaterHeader(frame As SpreadsheetTransportFrame, raw As SpreadsheetRangeData, column As Integer,
                                            required As Boolean, fallback As String, issues As List(Of SpreadsheetValidationIssue)) As String
        If Not required Then Return fallback
        Dim cell = raw.Rows(0)(column)
        If cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue) Then Return cell.TextValue
        issues.Add(MapIssue(frame, New SpreadsheetValidationIssue("header.invalid", SpreadsheetValidationSeverity.Error,
            "A text header is required for the selected agreement role.", "header", 1, column + 1)))
        Return Nothing
    End Function

    Private Shared Function HasCell(value As SpreadsheetCellValue) As Boolean
        Return value IsNot Nothing AndAlso value.Kind <> SpreadsheetCellKind.Blank
    End Function

    Private Shared Function IsMissingKey(value As SpreadsheetCellValue) As Boolean
        Return value Is Nothing OrElse value.Kind = SpreadsheetCellKind.Blank OrElse value.Kind = SpreadsheetCellKind.CellError OrElse
            (value.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(value.TextValue))
    End Function

    Private Shared Function ReadAuxiliary(frame As SpreadsheetTransportFrame, raw As SpreadsheetRangeData, row As Integer,
                                          column As Integer?, admitted As Boolean, sd As Boolean,
                                          issues As List(Of SpreadsheetValidationIssue)) As AgreementCell
        If Not column.HasValue Then Return Nothing
        Dim cell = raw.Rows(row)(column.Value)
        Dim value As Object = Nothing
        If admitted Then
            If sd AndAlso cell IsNot Nothing AndAlso cell.Kind = SpreadsheetCellKind.Number AndAlso cell.NumberValue > 0 Then
                value = cell.NumberValue
            ElseIf Not sd AndAlso cell IsNot Nothing AndAlso
                   (cell.Kind = SpreadsheetCellKind.Number OrElse cell.Kind = SpreadsheetCellKind.Bool OrElse
                   (cell.Kind = SpreadsheetCellKind.Text AndAlso Not String.IsNullOrWhiteSpace(cell.TextValue))) Then
                value = Primitive(New SpreadsheetCategoryValue(cell))
            Else
                issues.Add(MapIssue(frame, New SpreadsheetValidationIssue(If(sd, "agreement.sd", "agreement.key"), SpreadsheetValidationSeverity.Error,
                    If(sd, "A positive finite SD is required at the admitted pair's source row.", "A subject or group key is required at the admitted pair's source row."),
                    If(sd, "roles.sd", "roles.key"), row + 1, column.Value + 1)))
            End If
        End If
        Return SourceCell(frame, raw, row, column.Value, value)
    End Function

    Friend Shared Function Primitive(value As SpreadsheetCategoryValue) As Object
        Select Case value.Kind
            Case SpreadsheetCellKind.Number : Return value.NumberValue
            Case SpreadsheetCellKind.Bool : Return value.BooleanValue
            Case Else : Return value.TextValue
        End Select
    End Function

    Friend Shared Function SourceCell(frame As SpreadsheetTransportFrame, data As SpreadsheetRangeData,
                                      row As Integer, column As Integer, value As Object) As AgreementCell
        Return New AgreementCell(frame.SourceAt(row, column), data.Rows(row)(column), value)
    End Function

    Friend Shared Function MapIssue(frame As SpreadsheetTransportFrame, issue As SpreadsheetValidationIssue) As SpreadsheetValidationIssue
        If issue.SelectedRow <= 0 Then Return issue
        If issue.SelectedColumn <= 0 Then Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message,
            issue.FieldPath, 0, 0, frame.RowIds(issue.SelectedRow - 1), 0)
        Dim origin = frame.SourceAt(issue.SelectedRow - 1, issue.SelectedColumn - 1)
        If origin Is Nothing Then Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message,
            issue.FieldPath, 0, 0, frame.RowIds(issue.SelectedRow - 1), 0)
        Return New SpreadsheetValidationIssue(issue.Code, issue.Severity, issue.Message, issue.FieldPath,
            origin.SelectedRow, origin.SelectedColumn, origin.WorksheetRow, origin.WorksheetColumn)
    End Function

    Friend Shared Function CopyPolicy(policy As SpreadsheetCellPolicyOptions) As SpreadsheetCellPolicyOptions
        If policy Is Nothing Then Return New SpreadsheetCellPolicyOptions()
        Return New SpreadsheetCellPolicyOptions With {.MissingText = policy.MissingText, .Errors = policy.Errors, .NumericText = policy.NumericText,
            .NumericCultureName = policy.NumericCultureName, .AllowBooleanNumbers = policy.AllowBooleanNumbers, .AllowDateSerialNumbers = policy.AllowDateSerialNumbers}
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function

    Private Shared Function Refuse(code As String, message As String) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return Finish(Nothing, {Problem(code, message)})
    End Function

    Private Shared Function Finish(data As PreparedAgreementPairs, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedAgreementPairs)
        Return New SpreadsheetTypedParseResult(Of PreparedAgreementPairs)(data, New SpreadsheetValidationReport(issues))
    End Function

    Friend Shared Function Problem(code As String, message As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "agreement")
    End Function
End Class
