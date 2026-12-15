Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

Public NotInheritable Class AgreementIccSubject
    Friend Sub New(captureOrdinal As Integer, key As AgreementCell, measurements As IEnumerable(Of AgreementCell), included As Boolean,
                   Optional legacyWorksheetRow As Integer = 0)
        Me.CaptureOrdinal = captureOrdinal
        Me.Key = key
        Me.Measurements = Array.AsReadOnly(measurements.ToArray())
        Me.Included = included
        Me.LegacyWorksheetRow = legacyWorksheetRow
    End Sub

    Public ReadOnly Property CaptureOrdinal As Integer
    Public ReadOnly Property Key As AgreementCell
    Public ReadOnly Property Measurements As IReadOnlyList(Of AgreementCell)
    Public ReadOnly Property Included As Boolean
    Public ReadOnly Property LegacyWorksheetRow As Integer
End Class

Public NotInheritable Class PreparedAgreementIcc
    Inherits SpreadsheetAnalysisInput

    Friend Sub New(frame As SpreadsheetTransportFrame, oneWay As Boolean, labels As IEnumerable(Of String),
                   subjects As IEnumerable(Of AgreementIccSubject), validation As SpreadsheetValidationReport,
                   skipped As IEnumerable(Of SpreadsheetValidationIssue))
        Transport = frame
        Me.OneWay = oneWay
        Raters = Array.AsReadOnly(labels.ToArray())
        Me.Subjects = Array.AsReadOnly(subjects.ToArray())
        Me.Validation = validation
        AdmittedSubjects = Array.AsReadOnly(Me.Subjects.Where(Function(subject) subject.Included).ToArray())
        SkippedObservationCount = skipped.Count()
        SkippedDetails = Array.AsReadOnly(skipped.Take(100).ToArray())
    End Sub

    Public ReadOnly Property Transport As SpreadsheetTransportFrame
    Public ReadOnly Property OneWay As Boolean
    Public ReadOnly Property Raters As IReadOnlyList(Of String)
    Public ReadOnly Property Subjects As IReadOnlyList(Of AgreementIccSubject)
    Public ReadOnly Property AdmittedSubjects As IReadOnlyList(Of AgreementIccSubject)
    Public ReadOnly Property SkippedObservationCount As Integer
    Public ReadOnly Property SkippedDetails As IReadOnlyList(Of SpreadsheetValidationIssue)
    Public ReadOnly Property Validation As SpreadsheetValidationReport

    Friend Function RaggedValues() As Double()()
        If Not OneWay Then Throw New InvalidOperationException("The input has a complete two-way design.")
        Return AdmittedSubjects.Select(Function(subject) subject.Measurements.Where(Function(cell) cell.Value IsNot Nothing).
            Select(Function(cell) DirectCast(cell.Value, Double)).ToArray()).ToArray()
    End Function

    Friend Function CompleteValues() As Double(,)
        If OneWay Then Throw New InvalidOperationException("The input has a one-way design.")
        Dim values(AdmittedSubjects.Count - 1, Raters.Count - 1) As Double
        For row = 0 To AdmittedSubjects.Count - 1
            For column = 0 To Raters.Count - 1
                values(row, column) = DirectCast(AdmittedSubjects(row).Measurements(column).Value, Double)
            Next
        Next
        Return values
    End Function

    Friend Sub VerifyNative(values As Double(,))
        Dim captured = CompleteValues()
        If captured.GetLength(0) <> values.GetLength(0) OrElse captured.GetLength(1) <> values.GetLength(1) Then Throw ChangedCapture()
        For row = 0 To values.GetLength(0) - 1
            For column = 0 To values.GetLength(1) - 1
                If BitConverter.DoubleToInt64Bits(captured(row, column)) <> BitConverter.DoubleToInt64Bits(values(row, column)) Then Throw ChangedCapture()
            Next
        Next
    End Sub

    Friend Sub VerifyNative(values As Double()())
        Dim captured = RaggedValues()
        If captured.Length <> values.Length Then Throw ChangedCapture()
        For row = 0 To values.Length - 1
            If captured(row).Length <> values(row).Length Then Throw ChangedCapture()
            For column = 0 To values(row).Length - 1
                If BitConverter.DoubleToInt64Bits(captured(row)(column)) <> BitConverter.DoubleToInt64Bits(values(row)(column)) Then Throw ChangedCapture()
            Next
        Next
    End Sub

    Private Shared Function ChangedCapture() As ArgumentException
        Return New ArgumentException("The native ICC values no longer match their imported subject and measurement slots.")
    End Function
End Class

Public NotInheritable Class AgreementIccPreparation
    Private Sub New()
    End Sub

    Public Shared Function Prepare(frame As SpreadsheetTransportFrame, raters As IReadOnlyList(Of Integer), oneWay As Boolean,
                                    header As SpreadsheetHeaderMode, missing As SpreadsheetIncompleteObservationPolicy,
                                    Optional subjectColumn As Integer? = Nothing,
                                    Optional unexpected As UnexpectedNumericCellPolicy = UnexpectedNumericCellPolicy.Error,
                                    Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                    Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementIcc)
        Return Prepare(frame, raters, oneWay, header, missing, subjectColumn, unexpected, cellPolicy, cancellation, False)
    End Function

    ''' <summary>Preserves the selected rater identities and admits native one-way or two-way subject rows.</summary>
    Public Shared Function PrepareWorksheet(frame As SpreadsheetTransportFrame, raters As IReadOnlyList(Of Integer), oneWay As Boolean,
                                             header As SpreadsheetHeaderMode, unexpected As UnexpectedNumericCellPolicy,
                                             Optional cellPolicy As SpreadsheetCellPolicyOptions = Nothing,
                                             Optional cancellation As CancellationToken = Nothing) As SpreadsheetTypedParseResult(Of PreparedAgreementIcc)
        Return Prepare(frame, raters, oneWay, header, SpreadsheetIncompleteObservationPolicy.Skip, Nothing, unexpected,
                       cellPolicy, cancellation, True)
    End Function

    Private Shared Function Prepare(frame As SpreadsheetTransportFrame, raters As IReadOnlyList(Of Integer), oneWay As Boolean,
                                    header As SpreadsheetHeaderMode, missing As SpreadsheetIncompleteObservationPolicy,
                                    subjectColumn As Integer?, unexpected As UnexpectedNumericCellPolicy, cellPolicy As SpreadsheetCellPolicyOptions,
                                    cancellation As CancellationToken, worksheet As Boolean) As SpreadsheetTypedParseResult(Of PreparedAgreementIcc)
        cancellation.ThrowIfCancellationRequested()
        If frame Is Nothing OrElse raters Is Nothing Then Return Refuse("icc.capture", "A verified selection and explicit rater roles are required.")
        If (header <> SpreadsheetHeaderMode.None AndAlso header <> SpreadsheetHeaderMode.Required) OrElse
           Not [Enum].IsDefined(GetType(SpreadsheetIncompleteObservationPolicy), missing) OrElse
           Not [Enum].IsDefined(GetType(UnexpectedNumericCellPolicy), unexpected) Then Return Refuse("icc.options", "ICC requires explicit valid header and admission choices.")
        Dim raw = frame.Data
        If CLng(raw.RowCount) * raw.ColumnCount > 10000 Then Return Refuse("icc.cell-budget", "The ICC capture exceeds 10000 cells.")
        Dim raterColumns = raters.ToArray()
        If raterColumns.Length < 2 OrElse raterColumns.Distinct().Count() <> raterColumns.Length OrElse
           raterColumns.Any(Function(column) column < 0 OrElse column >= raw.ColumnCount) OrElse
           (subjectColumn.HasValue AndAlso (subjectColumn.Value < 0 OrElse subjectColumn.Value >= raw.ColumnCount OrElse raterColumns.Contains(subjectColumn.Value))) Then
            Return Refuse("icc.roles", "At least two distinct valid measurement columns and a separate subject key, if selected, are required.")
        End If
        Dim issues = AgreementPairPreparation.ValidateCells(frame, raw, cancellation)
        If issues.Count <> 0 Then Return Finish(Nothing, issues)
        Dim labels As New List(Of String)
        For Each column In raterColumns
            Dim label = "Series " & (labels.Count + 1).ToString(Globalization.CultureInfo.InvariantCulture)
            If header = SpreadsheetHeaderMode.Required Then
                Dim head = raw.Rows(0)(column)
                If head Is Nothing OrElse head.Kind <> SpreadsheetCellKind.Text OrElse String.IsNullOrWhiteSpace(head.TextValue) Then
                    issues.Add(CellIssue(frame, "icc.header", "A text rater header is required.", 0, column))
                Else
                    label = head.TextValue
                End If
            End If
            labels.Add(label)
        Next
        If labels.Distinct(StringComparer.Ordinal).Count() <> labels.Count Then issues.Add(AgreementPairPreparation.Problem("icc.duplicate-rater", "Raters require distinct labels."))
        If issues.Count <> 0 Then Return Finish(Nothing, issues)

        Dim policy = AgreementPairPreparation.CopyPolicy(cellPolicy)
        Dim admission As New UnexpectedNumericObservationAdmission(unexpected)
        Dim subjects As New List(Of AgreementIccSubject)
        Dim keys As New HashSet(Of String)(StringComparer.Ordinal)
        Dim minimumAttained As Integer = 0
        Dim observedRaters(raterColumns.Length - 1) As Boolean
        For row = If(header = SpreadsheetHeaderMode.Required, 1, 0) To raw.RowCount - 1
            cancellation.ThrowIfCancellationRequested()
            Dim key As AgreementCell = Nothing
            If subjectColumn.HasValue Then
                key = ReadSubject(frame, raw, row, subjectColumn.Value, policy, keys, issues)
            End If
            Dim cells As New List(Of AgreementCell)
            Dim firstMissing As Integer = -1
            For Each column In raterColumns
                Dim value As Object = Nothing
                Try
                    Dim evaluated = SpreadsheetCellValuePolicy.Evaluate(raw.Rows(row)(column), policy)
                    If evaluated.HasNumericValue Then
                        value = evaluated.NumericValue
                    ElseIf Not evaluated.IsMissing AndAlso Not admission.TrySkip(raw, evaluated, row, column) Then
                        issues.Add(CellIssue(frame, If(evaluated.IsError, "cell.excel-error", "cell.not-numeric"),
                            "A finite ICC measurement is required by the active cell policy.", row, column))
                    End If
                Catch ex As ArgumentException
                    issues.Add(CellIssue(frame, "cell.invalid-value", ex.Message, row, column))
                End Try
                If value Is Nothing AndAlso firstMissing = -1 Then firstMissing = column
                cells.Add(AgreementPairPreparation.SourceCell(frame, raw, row, column, value))
            Next
            Dim count = cells.Where(Function(cell) cell.Value IsNot Nothing).Count()
            Dim included = If(oneWay, count > 0, count = raterColumns.Length)
            If firstMissing >= 0 AndAlso (missing = SpreadsheetIncompleteObservationPolicy.Reject OrElse (oneWay AndAlso Not included AndAlso Not worksheet)) Then
                issues.Add(CellIssue(frame, If(count = 0, "icc.empty-subject", "icc.incomplete-subject"),
                    "The ICC subject does not meet the active missing-measurement policy.", row, firstMissing))
            End If
            If worksheet AndAlso Not included Then
                Dim excluded = CellIssue(frame, "icc.subject-skipped",
                    If(count = 0, "This subject has no admitted measurements.", "This subject lacks a measurement in the common two-way rater set."),
                    row, firstMissing)
                issues.Add(New SpreadsheetValidationIssue(excluded.Code, SpreadsheetValidationSeverity.Warning, excluded.Message,
                    excluded.FieldPath, excluded.SelectedRow, excluded.SelectedColumn, excluded.WorksheetRow, excluded.WorksheetColumn))
            End If
            For index = 0 To cells.Count - 1
                observedRaters(index) = observedRaters(index) OrElse cells(index).Value IsNot Nothing
            Next
            subjects.Add(New AgreementIccSubject(row + 1, key, cells, included))
            If included Then minimumAttained += 1
        Next
        If worksheet Then
            For index = 0 To observedRaters.Length - 1
                If Not observedRaters(index) Then
                    issues.Add(CellIssue(frame, "icc.unobserved-rater", "This selected rater has no admitted numeric measurements.",
                        0, raterColumns(index)))
                End If
            Next
        End If
        If minimumAttained < 2 Then issues.Add(AgreementPairPreparation.Problem("icc.too-few-subjects", "At least two admitted subjects are required."))
        Dim skipped = admission.SkippedObservations.Select(Function(issue) AgreementPairPreparation.MapIssue(frame, issue)).ToArray()
        If unexpected = UnexpectedNumericCellPolicy.Warn AndAlso skipped.Length > 0 Then
            issues.Add(New SpreadsheetValidationIssue("icc.observations-skipped", SpreadsheetValidationSeverity.Warning,
                "Unexpected numeric ICC measurements were ignored. See the skipped observation count and source details.", "measurements"))
        End If
        Dim validation As New SpreadsheetValidationReport(issues)
        If validation.HasErrors Then Return New SpreadsheetTypedParseResult(Of PreparedAgreementIcc)(Nothing, validation)
        Return New SpreadsheetTypedParseResult(Of PreparedAgreementIcc)(New PreparedAgreementIcc(frame, oneWay, labels, subjects, validation, skipped), validation)
    End Function

    Private Shared Function ReadSubject(frame As SpreadsheetTransportFrame, raw As SpreadsheetRangeData, row As Integer,
                                       column As Integer, policy As SpreadsheetCellPolicyOptions, keys As HashSet(Of String),
                                       issues As List(Of SpreadsheetValidationIssue)) As AgreementCell
        Dim category As SpreadsheetCategoryValue = Nothing
        Dim missing As Boolean
        Dim localIssues As New List(Of SpreadsheetValidationIssue)
        RectangularCategoricalParsers.ReadCategory(raw, row, column, policy, False, localIssues, category, missing)
        issues.AddRange(localIssues.Select(Function(issue) AgreementPairPreparation.MapIssue(frame, issue)))
        If category Is Nothing OrElse (category.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(category.TextValue)) Then
            issues.Add(CellIssue(frame, "icc.subject", "A subject key is required.", row, column))
            Return AgreementPairPreparation.SourceCell(frame, raw, row, column, Nothing)
        End If
        If Not keys.Add(category.Key) Then issues.Add(CellIssue(frame, "icc.duplicate-subject", "A wide ICC subject occurs more than once.", row, column))
        Return AgreementPairPreparation.SourceCell(frame, raw, row, column, AgreementPairPreparation.Primitive(category))
    End Function

    Friend Shared Function FromComplete(matrix As Double(,), names As String(), evidence As SpreadsheetNumericBlocks) As PreparedAgreementIcc
        Dim blocks = BlockedSubjectInputAdapter.FromComplete(matrix, names, evidence)
        If blocks.Validation.HasErrors Then Throw New SpreadsheetInputValidationException(blocks.Validation)
        Dim subjects As New List(Of AgreementIccSubject)
        For row = 0 To matrix.GetLength(0) - 1
            Dim cells As New List(Of AgreementCell)
            For column = 0 To matrix.GetLength(1) - 1
                cells.Add(New AgreementCell(Nothing, Nothing, matrix(row, column)))
            Next
            subjects.Add(New AgreementIccSubject(row + 1, Nothing, cells, True))
        Next
        Return New PreparedAgreementIcc(Nothing, False, names, subjects, blocks.Validation, Array.Empty(Of SpreadsheetValidationIssue)())
    End Function

    Private Shared Function CellIssue(frame As SpreadsheetTransportFrame, code As String, message As String,
                                      row As Integer, column As Integer) As SpreadsheetValidationIssue
        Return AgreementPairPreparation.MapIssue(frame, New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error,
            message, "icc.capture", row + 1, column + 1))
    End Function

    Private Shared Function Refuse(code As String, message As String) As SpreadsheetTypedParseResult(Of PreparedAgreementIcc)
        Return Finish(Nothing, {AgreementPairPreparation.Problem(code, message)})
    End Function

    Private Shared Function Finish(data As PreparedAgreementIcc, issues As IEnumerable(Of SpreadsheetValidationIssue)) As SpreadsheetTypedParseResult(Of PreparedAgreementIcc)
        Return New SpreadsheetTypedParseResult(Of PreparedAgreementIcc)(data, New SpreadsheetValidationReport(issues))
    End Function
End Class
