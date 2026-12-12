Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.DataManagement

''' <summary>Pure adapter after Windows acquisition. No active application, controls or writes.</summary>
Public NotInheritable Class WindowsPairedInputAdapter
    ' Operation-keyed immutable parser evidence. No synthetic IDs or native object ownership.
    Private Shared ReadOnly blockEvidence As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsPairedData, SpreadsheetNumericBlocks)
    Private Shared ReadOnly pairEvidence As New System.Runtime.CompilerServices.ConditionalWeakTable(Of TwoGroupsPairedData, SpreadsheetPairedNumericInput)
    Private Shared ReadOnly nestedEvidence As New System.Runtime.CompilerServices.ConditionalWeakTable(Of MultiGroupsPairedDataObj, NestedSelectionEvidence)
    Private NotInheritable Class NestedSelectionEvidence
        Public Sub New(original As SpreadsheetNestedInput, coreInput As SpreadsheetNestedInput)
            Me.Original = original : Me.CoreInput = coreInput
        End Sub
        Public ReadOnly Property Original As SpreadsheetNestedInput
        Public ReadOnly Property CoreInput As SpreadsheetNestedInput
    End Class
    Private Sub New()
    End Sub

    Friend Shared Function CaptureAgreement(imported As DataObj, values As Object(,),
                                           Optional operation As WindowsImportOperation = Nothing) As LegacyAgreementCapture
        Dim frame = AgreementFrame(imported)
        operation?.VerifyAgreementRole(0, imported, frame)
        Dim expected = VerifyAgreementImport(imported, frame)
        Dim evaluated = ArrayUtilities.Array2objArray(expected.DataDbl)
        VerifyAgreementMatrix(values, evaluated)
        Return New LegacyAgreementCapture(frame, expected.RowIds, expected.varNames, evaluated, evaluated,
            New AgreementPairRoles(0, 1), True, False, operation?.AgreementIdentity)
    End Function

    Friend Shared Function CaptureMixedAgreement(imported As DataObj, values As Object(,), keyed As Boolean, categorical As Boolean,
                                                header As Boolean, operation As WindowsImportOperation) As LegacyAgreementCapture
        Dim frame = AgreementFrame(imported)
        Dim characterColumns = If(keyed OrElse categorical, 1, -1)
        Dim skipRows = If(header, 1, 0)
        operation.VerifyAgreementRole(0, imported, frame, characterColumns, skipRows)
        Dim expected = VerifyAgreementImport(imported, frame, characterColumns, skipRows, categorical AndAlso Not header)
        VerifyAgreementMatrix(values, expected.FinalData)
        Dim roles = If(keyed, New AgreementPairRoles(1, 2, 0), New AgreementPairRoles(0, 1))
        Dim evaluated = DirectCast(expected.FinalData.Clone(), Object(,))
        If Not categorical Then
            For Each column In {roles.ReferenceColumn, roles.TestColumn}
                Dim converted = ArrayUtilities.Array2dblArray(ArrayUtilities.GetColumn(expected.FinalData, column))
                For row = 0 To converted.Length - 1
                    evaluated(row, column) = converted(row)
                Next
            Next
        End If
        Return New LegacyAgreementCapture(frame, expected.RowIds, expected.varNames, expected.FinalData, evaluated,
            roles, Not categorical, header, operation.AgreementIdentity)
    End Function

    ' Replay the original DataObj projection on the independently verified physical table.
    ' This preserves culture conversion, the actual header skip, ragged column slots and native bit patterns.
    Private Shared Function VerifyAgreementImport(imported As DataObj, frame As SpreadsheetTransportFrame,
                                                 Optional characterColumns As Integer = -1, Optional skipRows As Integer = 0,
                                                 Optional defaultCategoricalNames As Boolean = False) As DataObj
        If frame Is Nothing Then Return imported
        Dim expected As New DataObj With {.bAllowMissing = imported.AllowMissing}
        expected.LoadCoreDataTable(imported.CoreTable, characterColumns, skipRows, cloneTable:=False)
        If defaultCategoricalNames Then expected.varNames = {"Group 1", "Group 2"}
        If imported.RowIds Is Nothing OrElse Not imported.RowIds.SequenceEqual(expected.RowIds) OrElse
           imported.varNames Is Nothing OrElse Not imported.varNames.SequenceEqual(expected.varNames, StringComparer.Ordinal) Then
            Throw New ArgumentException("The native agreement input changed its imported rows or variable names.")
        End If
        VerifyAgreementMatrix(imported.FinalData, expected.FinalData)
        Return expected
    End Function

    Private Shared Sub VerifyAgreementMatrix(actual As Object(,), expected As Object(,))
        If actual Is Nothing OrElse expected Is Nothing OrElse actual.GetLength(0) <> expected.GetLength(0) OrElse
           actual.GetLength(1) <> expected.GetLength(1) Then Throw ChangedAgreementMatrix()
        For row = 0 To actual.GetLength(0) - 1
            For column = 0 To actual.GetLength(1) - 1
                If Not LegacyAgreementCapture.SamePrimitive(actual(row, column), expected(row, column)) Then Throw ChangedAgreementMatrix()
            Next
        Next
    End Sub

    Private Shared Function ChangedAgreementMatrix() As ArgumentException
        Return New ArgumentException("The evaluated agreement values do not match the imported measurement slots.")
    End Function

    Private Shared Function AgreementFrame(imported As DataObj) As SpreadsheetTransportFrame
        Dim table = imported.CoreTable
        Dim physical = ExcelDnaDataImporter.GetPhysicalImportEvidence(table)
        Dim frame As SpreadsheetTransportFrame = Nothing
        If physical IsNot Nothing Then
            If Not physical.Success Then Throw New SpreadsheetInputValidationException(physical.Validation)
            frame = physical.Data
            Dim culture = CultureInfo.CurrentCulture
            Dim expected = frame.ToCoreDataTable(ExcelDnaDataImporter.PhysicalColumnNames(frame), New SpreadsheetCellPolicyOptions With {
                .Errors = SpreadsheetErrorPolicy.TreatAsMissing, .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText,
                .NumericText = If(culture.Equals(CultureInfo.InvariantCulture), SpreadsheetNumericTextPolicy.Invariant, SpreadsheetNumericTextPolicy.ExplicitCulture),
                .NumericCultureName = culture.Name})
            If table.RowIds Is Nothing OrElse Not table.RowIds.SequenceEqual(expected.RowIds) OrElse table.ColumnNames Is Nothing OrElse
               Not table.ColumnNames.SequenceEqual(expected.ColumnNames, StringComparer.Ordinal) OrElse table.RowCount <> expected.RowCount OrElse
               table.ColumnCount <> expected.ColumnCount OrElse table.FirstSourceRow <> expected.FirstSourceRow OrElse
               table.FirstSourceColumn <> expected.FirstSourceColumn OrElse table.SourceInfo Is Nothing OrElse
               table.SourceInfo.SheetName <> expected.SourceInfo.SheetName OrElse table.NumericMatrix Is Nothing OrElse
               table.NumericMatrix.GetLength(0) <> expected.RowCount OrElse table.NumericMatrix.GetLength(1) <> expected.ColumnCount Then
                Throw New ArgumentException("The imported agreement range disagrees with its physical source map.")
            End If
            For row = 0 To expected.RowCount - 1
                For column = 0 To expected.ColumnCount - 1
                    Dim actualValue = table.ObjectMatrix(row, column), expectedValue = expected.ObjectMatrix(row, column)
                    If Not LegacyAgreementCapture.SamePrimitive(actualValue, expectedValue) OrElse
                       BitConverter.DoubleToInt64Bits(table.NumericMatrix(row, column)) <> BitConverter.DoubleToInt64Bits(expected.NumericMatrix(row, column)) Then
                        Throw New ArgumentException("The native agreement input changed after physical acquisition.")
                    End If
                Next
            Next
        End If
        Return frame
    End Function

    Friend Shared Function CaptureIcc(imported As DataObj, values As Double(,), oneWay As Boolean,
                                     Optional operation As WindowsImportOperation = Nothing) As PreparedAgreementIcc
        Dim frame = AgreementFrame(imported)
        operation?.VerifyAgreementRole(0, imported, frame)
        Dim expected = VerifyAgreementImport(imported, frame)
        If oneWay <> expected.AllowMissing Then Throw New ArgumentException("The known native ICC admission policy does not match the selected design.")
        VerifyAgreementMatrix(ArrayUtilities.Array2objArray(values), ArrayUtilities.Array2objArray(expected.DataDbl))
        Dim raw = If(frame Is Nothing, Nothing, frame.Data)
        Dim selected = expected.RowIds
        Dim table = expected.CoreTable
        If selected Is Nothing OrElse selected.Length <> values.GetLength(0) OrElse
           selected.Any(Function(row) row < 1) OrElse selected.Distinct().Count() <> selected.Length Then
            Throw New ArgumentException("The native ICC subject rows disagree with the source capture.")
        End If
        Dim sourceColumns = If(table Is Nothing, values.GetLength(1), table.ColumnCount)
        Dim originalColumns = Enumerable.Range(0, sourceColumns).Where(Function(column) Not oneWay OrElse
            selected.Any(Function(row) expected.RawData(row, column) IsNot Nothing)).ToArray()
        If originalColumns.Length <> values.GetLength(1) OrElse expected.varNames.Length <> originalColumns.Length Then
            Throw New ArgumentException("The native ICC measurement columns disagree with the source capture.")
        End If
        Dim columnLookup = originalColumns.Select(Function(column, index) (column, index)).ToDictionary(Function(p) p.column, Function(p) p.index)
        Dim selectedLookup = selected.Select(Function(row, index) (row, index)).ToDictionary(Function(p) p.row, Function(p) p.index)
        Dim sourceRows = If(frame Is Nothing, selected, frame.RowIds.ToArray())
        Dim records As New List(Of AgreementIccSubject)
        Dim admitted = 0
        For row = 0 To sourceRows.Length - 1
            Dim capturedIndex As Integer
            Dim included = selectedLookup.TryGetValue(sourceRows(row), capturedIndex)
            If included AndAlso capturedIndex <> admitted Then Throw New ArgumentException("The native ICC subject order changed.")
            Dim measurements As New List(Of AgreementCell)
            For column = 0 To sourceColumns - 1
                Dim compactColumn As Integer
                Dim value As Object = Nothing
                If included AndAlso columnLookup.TryGetValue(column, compactColumn) AndAlso Not Double.IsNaN(values(capturedIndex, compactColumn)) Then
                    value = values(capturedIndex, compactColumn)
                End If
                measurements.Add(If(frame Is Nothing, New AgreementCell(Nothing, Nothing, value),
                    AgreementPairPreparation.SourceCell(frame, raw, row, column, value)))
            Next
            records.Add(New AgreementIccSubject(row + 1, Nothing, measurements, included, sourceRows(row)))
            If included Then admitted += 1
        Next
        If admitted <> selected.Length Then Throw New ArgumentException("A native ICC subject is outside the physical capture.")
        Dim labels = If(table Is Nothing, expected.varNames, table.ColumnNames)
        Return New PreparedAgreementIcc(frame, oneWay, labels, records, New SpreadsheetValidationReport(Array.Empty(Of SpreadsheetValidationIssue)()),
            Array.Empty(Of SpreadsheetValidationIssue)())
    End Function

    Friend Shared Function CaptureAgreementAuxiliary(operation As WindowsImportOperation, isReference As Boolean,
                                                    pairs As PreparedAgreementPairs) As LegacyAgreementStandardDeviations
        pairs.VerifyNativeOperation(operation?.AgreementIdentity)
        Dim roleIndex = If(isReference, 1, 2)
        Dim imported As New DataObj
        operation.ImportInto(roleIndex, imported)
        Dim frame = AgreementFrame(imported)
        operation.VerifyAgreementRole(roleIndex, imported, frame)
        Dim expected = VerifyAgreementImport(imported, frame)
        Dim rows = pairs.Pairs.Select(Function(pair) pair.LegacyWorksheetRow).ToArray()
        Dim values = SelectStandardDeviationRows(expected, rows, If(isReference, "SDx", "SDy"))
        Dim raw = If(frame Is Nothing, Nothing, frame.Data)
        Dim positions = If(frame Is Nothing, Nothing, frame.RowIds.Select(Function(row, index) (row, index)).ToDictionary(Function(p) p.row, Function(p) p.index))
        Dim cells(values.Length - 1) As AgreementCell
        For index = 0 To cells.Length - 1
            If Double.IsNaN(values(index)) OrElse Double.IsInfinity(values(index)) OrElse values(index) <= 0.0R Then
                Throw New ArgumentException("Each admitted pair requires a finite positive pointwise SD.")
            End If
            Dim capturedIndex As Integer
            If positions Is Nothing Then
                cells(index) = New AgreementCell(Nothing, Nothing, values(index))
            ElseIf positions.TryGetValue(rows(index), capturedIndex) Then
                cells(index) = AgreementPairPreparation.SourceCell(frame, raw, capturedIndex, 0, values(index))
            Else
                Throw New ArgumentException("The pointwise SD row is outside the physical capture.")
            End If
        Next
        Return New LegacyAgreementStandardDeviations(operation.AgreementIdentity, isReference, rows, cells)
    End Function

    Friend Shared Function SelectStandardDeviationRows(imported As DataObj, expectedRows As Integer(), label As String) As Double()
        If imported Is Nothing OrElse imported.bZeroValid OrElse imported.nCols <> 1 OrElse imported.RowIds Is Nothing OrElse expectedRows Is Nothing OrElse expectedRows.Length = 0 Then Throw New ArgumentException("The " & label & " range must contain one numeric column aligned with the X/Y worksheet rows.")
        Dim positions As New Dictionary(Of Integer, Integer)
        For index = 0 To imported.RowIds.Length - 1
            positions.Add(imported.RowIds(index), index)
        Next
        Dim result(expectedRows.Length - 1) As Double
        Dim values = imported.DataDbl
        For index = 0 To expectedRows.Length - 1
            Dim position As Integer
            If Not positions.TryGetValue(expectedRows(index), position) Then Throw New ArgumentException("The " & label & " range has no valid value on paired worksheet row " & expectedRows(index).ToString(CultureInfo.InvariantCulture) & ".")
            result(index) = values(position, 0)
        Next
        Return result
    End Function

    ''' <summary>Preserve legacy importer conversion, including text numeric culture and whole-row dropping.
    ''' Physical columns are unknown: joined acquisition does not supply trustworthy per-column coordinates.</summary>
    Public Shared Function Capture(imported As DataObj, Optional labelColumns As Integer = 0,
                                   Optional workbookId As String = "", Optional worksheetId As String = "") As SpreadsheetRangeData
        If imported Is Nothing OrElse imported.CoreTable Is Nothing Then Return Nothing
        Dim table = imported.CoreTable
        Dim snapshot As New SpreadsheetRangeData With {.RowCount = table.RowCount, .ColumnCount = table.ColumnCount,
            .StartRow = table.FirstSourceRow, .StartColumn = 0, .WorkbookId = workbookId, .WorksheetId = worksheetId,
            .WorksheetName = If(table.SourceInfo Is Nothing, "", table.SourceInfo.SheetName)}
        For r = 0 To table.RowCount - 1
            Dim row As New List(Of SpreadsheetCellValue)
            For c = 0 To table.ColumnCount - 1
                Dim raw = table.ObjectMatrix(r, c)
                If CoreDataTable.IsMissingValue(raw) Then
                    row.Add(SpreadsheetCellValue.BlankCell())
                ElseIf c < labelColumns Then
                    row.Add(SpreadsheetCellValue.TextCell(Convert.ToString(raw, CultureInfo.CurrentCulture)))
                Else
                    Dim value = table.NumericMatrix(r, c)
                    ' NumericMatrix uses NaN for nonnumeric cells. Preserve genuine numeric NaN for diagnostics.
                    Dim parsed As Double
                    Dim numericNaN = Double.IsNaN(value) AndAlso
                        ((TypeOf raw Is Double AndAlso Double.IsNaN(CDbl(raw))) OrElse
                         (TypeOf raw Is Single AndAlso Single.IsNaN(CSng(raw))) OrElse
                         (TypeOf raw Is String AndAlso Double.TryParse(CStr(raw), parsed) AndAlso Double.IsNaN(parsed)))
                    row.Add(If(Not Double.IsNaN(value) OrElse numericNaN, SpreadsheetCellValue.NumberCell(value), SpreadsheetCellValue.BlankCell()))
                End If
            Next
            snapshot.Rows.Add(row)
        Next
        Return WindowsSpreadsheetTransport.Require(SpreadsheetSelectionTransport.Capture(snapshot, table.RowIds)).Data
    End Function

    Public Shared Function SelectPairs(imported As DataObj, ByRef errorText As String) As TwoGroupsPairedData
        Dim result = PairedBlockInputPolicy.ParsePairs(Capture(imported), New SpreadsheetPairedParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip}, If(imported Is Nothing OrElse imported.CoreTable Is Nothing, Nothing, imported.CoreTable.RowIds))
        If Not Accept(result.Validation, errorText) Then Return Nothing
        Dim values(result.Data.Count - 1, 1) As Double
        For i = 0 To result.Data.Count - 1
            values(i, 0) = result.Data.Pairs(i).First.Value
            values(i, 1) = result.Data.Pairs(i).Second.Value
        Next
        Dim admitted = New TwoGroupsPairedData With {.X = values, .name1 = imported.varNames(0), .name2 = imported.varNames(1)}
        Dim physical = ExcelDnaDataImporter.GetPhysicalImportEvidence(imported.CoreTable)
        Dim pairs As New List(Of SpreadsheetNumericPair)
        For Each pair In result.Data.Pairs
            Dim first = pair.First, second = pair.Second
            If physical IsNot Nothing AndAlso physical.Success Then
                Dim firstSource = physical.Data.SourceAt(first.SelectedRow - 1, 0)
                Dim secondSource = physical.Data.SourceAt(second.SelectedRow - 1, 1)
                first = New SpreadsheetNumericObservation(first.Value, firstSource.SelectedRow, firstSource.SelectedColumn, firstSource.WorksheetRow, firstSource.WorksheetColumn)
                second = New SpreadsheetNumericObservation(second.Value, secondSource.SelectedRow, secondSource.SelectedColumn, secondSource.WorksheetRow, secondSource.WorksheetColumn)
            End If
            pairs.Add(New SpreadsheetNumericPair(first, second))
        Next
        pairEvidence.Add(admitted, New SpreadsheetPairedNumericInput(admitted.name1, admitted.name2, pairs))
        Return admitted
    End Function

    ''' <summary>Immutable parser evidence for these admitted pairs. Unknown columns remain zero.
    ''' No source cells are read and no mutable input array is returned.</summary>
    Public Shared Function GetPairEvidence(data As TwoGroupsPairedData) As SpreadsheetPairedNumericInput
        Dim result As SpreadsheetPairedNumericInput = Nothing
        If data IsNot Nothing Then pairEvidence.TryGetValue(data, result)
        Return result
    End Function

    Public Shared Function SelectBlocks(imported As DataObj, ByRef errorText As String) As MultiGroupsPairedData
        Dim result = PairedBlockInputPolicy.ParseBlocks(Capture(imported), New SpreadsheetBlockParseOptions With {
            .Missing = SpreadsheetIncompleteObservationPolicy.Skip, .MinimumTreatments = 2},
            If(imported Is Nothing OrElse imported.CoreTable Is Nothing, Nothing, imported.CoreTable.RowIds),
            If(imported Is Nothing, Nothing, imported.varNames))
        If Not Accept(result.Validation, errorText) Then Return Nothing
        Dim legacy = New MultiGroupsPairedData With {.X = result.Data.Matrix, .varNames = result.Data.Names.ToArray()}
        blockEvidence.Add(legacy, result.Data)
        Return legacy
    End Function

    Public Shared Function SelectNested(imported As DataObj, ByRef errorText As String) As MultiGroupsPairedDataObj
        Dim result = PairedBlockInputPolicy.ParseNested(Capture(imported, 2),
            If(imported Is Nothing OrElse imported.CoreTable Is Nothing, Nothing, imported.CoreTable.RowIds))
        If Not Accept(result.Validation, errorText) Then Return Nothing
        ' Keep the legacy categorical runtime types, extra response columns and Core's existing sorting semantics.
        Dim rowLookup = imported.RowIds.Select(Function(id, index) New With {.Id = id, .Index = index}).ToDictionary(Function(p) p.Id, Function(p) p.Index)
        Dim matrix(result.Data.Responses.Blocks.Count - 1, imported.FinalData.GetLength(1) - 1) As Object
        For r = 0 To result.Data.Responses.Blocks.Count - 1
            Dim index = rowLookup(result.Data.Responses.Blocks(r)(0).WorksheetRow)
            For c = 0 To matrix.GetLength(1) - 1
                matrix(r, c) = imported.FinalData(index, c)
            Next
        Next
        Dim legacy = New MultiGroupsPairedDataObj With {.X = matrix, .varNames = CType(imported.varNames.Clone(), String())}
        'DataObj may stringify a whole response column when any numeric text is
        'present. On .NET Framework this can round Double.ToString to 15 digits.
        'Keep original captured values separately; Core receives matrix verbatim.
        Dim coreResponses As New List(Of IEnumerable(Of SpreadsheetNumericObservation))
        For r = 0 To matrix.GetLength(0) - 1
            Dim cells As New List(Of SpreadsheetNumericObservation)
            For c = 0 To result.Data.Responses.Names.Count - 1
                Dim source = result.Data.Responses.Blocks(r)(c)
                cells.Add(New SpreadsheetNumericObservation(Convert.ToDouble(matrix(r, c + 2), CultureInfo.CurrentCulture),
                    source.SelectedRow, source.SelectedColumn, source.WorksheetRow, source.WorksheetColumn))
            Next
            coreResponses.Add(cells)
        Next
        Dim coreInput As New SpreadsheetNestedInput(result.Data.GroupLabels, result.Data.NestedLabels,
            New SpreadsheetNumericBlocks(result.Data.Responses.Names, coreResponses))
        nestedEvidence.Add(legacy, New NestedSelectionEvidence(result.Data, coreInput))
        Return legacy
    End Function

    Public Shared Function GetBlockEvidence(data As MultiGroupsPairedData) As SpreadsheetNumericBlocks
        Dim result As SpreadsheetNumericBlocks = Nothing
        If data IsNot Nothing Then blockEvidence.TryGetValue(data, result)
        Return result
    End Function

    Public Shared Function GetNestedEvidence(data As MultiGroupsPairedDataObj) As SpreadsheetNestedInput
        Dim result As NestedSelectionEvidence = Nothing
        If data IsNot Nothing Then nestedEvidence.TryGetValue(data, result)
        Return If(result Is Nothing, Nothing, result.Original)
    End Function

    ''' <summary>Actual surviving Core-input numbers with original coordinates.
    ''' Raw captured numbers remain available separately through GetNestedEvidence.</summary>
    Public Shared Function GetNestedCoreInput(data As MultiGroupsPairedDataObj) As SpreadsheetNestedInput
        Dim result As NestedSelectionEvidence = Nothing
        If data IsNot Nothing Then nestedEvidence.TryGetValue(data, result)
        Return If(result Is Nothing, Nothing, result.CoreInput)
    End Function

    Public Shared Function AlignHotelling(first As DataObj, second As DataObj, firstWorkbook As String, firstSheet As String,
                                          secondWorkbook As String, secondSheet As String, ByRef errorText As String) As Integer()
        ' This path deliberately uses the producer's independently complete rows, then joins their real physical IDs.
        Dim a = CaptureClean(first, firstWorkbook, firstSheet), b = CaptureClean(second, secondWorkbook, secondSheet)
        Dim result = PairedBlockInputPolicy.AlignRows(a, If(first Is Nothing, Nothing, first.RowIds), b, If(second Is Nothing, Nothing, second.RowIds))
        If Not Accept(result.Validation, errorText) Then Return Nothing
        Return result.Data.FirstRows.Select(Function(r) first.RowIds(r - 1)).ToArray()
    End Function

    Private Shared Function CaptureClean(imported As DataObj, workbook As String, sheet As String) As SpreadsheetRangeData
        If imported Is Nothing OrElse imported.FinalData Is Nothing Then Return Nothing
        Dim values = imported.DataDbl
        Dim snapshot As New SpreadsheetRangeData With {.RowCount = values.GetLength(0), .ColumnCount = values.GetLength(1), .WorkbookId = workbook, .WorksheetId = sheet}
        For r = 0 To values.GetLength(0) - 1
            Dim row As New List(Of SpreadsheetCellValue)
            For c = 0 To values.GetLength(1) - 1
                row.Add(SpreadsheetCellValue.NumberCell(values(r, c)))
            Next
            snapshot.Rows.Add(row)
        Next
        Return snapshot
    End Function

    Public Shared Function Accept(report As SpreadsheetValidationReport, ByRef errorText As String) As Boolean
        If report.HasErrors Then
            errorText = report.Issues.First(Function(i) i.Severity = SpreadsheetValidationSeverity.Error).Message
            Return False
        End If
        Return True
    End Function
End Class
