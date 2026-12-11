Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

Public Enum BlockedSubjectMissingPolicy
    Reject = 0
    SkipIncompleteBlocks = 1
    PreserveIncomplete = 2
End Enum

Public Enum BlockedResponsePresence
    Present = 0
    ObservedMissing = 1
    AbsentCombination = 2
End Enum

''' <summary>Domain policy, independent of any statistical method's eligibility rules.</summary>
Public NotInheritable Class BlockedSubjectOptions
    Public Sub New(Optional missing As BlockedSubjectMissingPolicy = BlockedSubjectMissingPolicy.Reject,
                   Optional minimumBlocks As Integer = 1, Optional minimumTreatments As Integer = 2)
        If Not [Enum].IsDefined(GetType(BlockedSubjectMissingPolicy), missing) OrElse minimumBlocks < 1 OrElse minimumTreatments < 1 Then Throw New ArgumentException("Invalid blocked-subject policy or minima.")
        Me.Missing = missing : Me.MinimumBlocks = minimumBlocks : Me.MinimumTreatments = minimumTreatments
    End Sub
    Public ReadOnly Property Missing As BlockedSubjectMissingPolicy
    Public ReadOnly Property MinimumBlocks As Integer
    Public ReadOnly Property MinimumTreatments As Integer
End Class

''' <summary>One observed slot; absent combinations have no source. Ordinal preserves source encounter order.</summary>
Public NotInheritable Class BlockedSubjectCell
    Friend Sub New(subjectIndex As Integer, treatmentIndex As Integer, ordinal As Integer,
                   presence As BlockedResponsePresence, response As SpreadsheetNumericObservation,
                   source As SpreadsheetFrameCell, subjectSource As SpreadsheetFrameCell,
                   visitSource As SpreadsheetFrameCell, groupSource As SpreadsheetFrameCell)
        Me.SubjectIndex = subjectIndex : Me.TreatmentIndex = treatmentIndex : Me.ObservationOrdinal = ordinal
        Me.Presence = presence : Me.Response = response : Me.ResponseSource = source
        Me.SubjectSource = subjectSource : Me.VisitSource = visitSource : Me.GroupSource = groupSource
    End Sub
    Public ReadOnly Property SubjectIndex As Integer
    Public ReadOnly Property TreatmentIndex As Integer
    Public ReadOnly Property ObservationOrdinal As Integer
    Public ReadOnly Property Presence As BlockedResponsePresence
    Public ReadOnly Property Response As SpreadsheetNumericObservation
    Public ReadOnly Property ResponseSource As SpreadsheetFrameCell
    Public ReadOnly Property SubjectSource As SpreadsheetFrameCell
    Public ReadOnly Property VisitSource As SpreadsheetFrameCell
    Public ReadOnly Property GroupSource As SpreadsheetFrameCell
End Class

''' <summary>Immutable admitted sparse grid, exclusions and exact per-cell origins. No inference or wire format.</summary>
Public NotInheritable Class BlockedSubjectPreparation
    Inherits SpreadsheetAnalysisInput
    Private ReadOnly slots As Dictionary(Of Tuple(Of Integer, Integer), BlockedSubjectCell)
    Friend Sub New(subjects As IEnumerable(Of SpreadsheetCategoryValue), names As IEnumerable(Of String),
                   visits As IEnumerable(Of SpreadsheetCategoryValue), cells As IEnumerable(Of BlockedSubjectCell),
                   included As IEnumerable(Of Integer), options As BlockedSubjectOptions,
                   frame As SpreadsheetRectangularDataFrameInput, issues As IEnumerable(Of SpreadsheetValidationIssue),
                   denseAvailable As Boolean, Optional headers As IEnumerable(Of SpreadsheetFrameCell) = Nothing, Optional wideSources As SpreadsheetNumericBlocks = Nothing)
        Me.Subjects = Array.AsReadOnly(subjects.ToArray())
        Me.TreatmentNames = Array.AsReadOnly(names.ToArray())
        Me.Visits = Array.AsReadOnly(visits.ToArray())
        Me.Cells = Array.AsReadOnly(cells.ToArray())
        Me.IncludedSubjects = Array.AsReadOnly(included.ToArray())
        Me.ExcludedSubjects = Array.AsReadOnly(Enumerable.Range(0, Me.Subjects.Count).Except(Me.IncludedSubjects).ToArray())
        Me.Options = options : Me.SourceFrame = frame : Me.Validation = New SpreadsheetValidationReport(issues)
        Me.DenseProjectionAvailable = denseAvailable
        Me.WideSources = wideSources
        Me.SourceHeaders = Array.AsReadOnly(If(headers, Enumerable.Empty(Of SpreadsheetFrameCell)()).ToArray())
        slots = Me.Cells.ToDictionary(Function(c) Tuple.Create(c.SubjectIndex, c.TreatmentIndex))
    End Sub
    ''' <summary>Nothing entries mean anonymous wide block ordinals, never invented patient IDs.</summary>
    Public ReadOnly Property Subjects As IReadOnlyList(Of SpreadsheetCategoryValue)
    Public ReadOnly Property Visits As IReadOnlyList(Of SpreadsheetCategoryValue)
    Public ReadOnly Property TreatmentNames As IReadOnlyList(Of String)
    Public ReadOnly Property Cells As IReadOnlyList(Of BlockedSubjectCell)
    Public ReadOnly Property IncludedSubjects As IReadOnlyList(Of Integer)
    Public ReadOnly Property ExcludedSubjects As IReadOnlyList(Of Integer)
    Public ReadOnly Property Options As BlockedSubjectOptions
    Public ReadOnly Property SourceFrame As SpreadsheetRectangularDataFrameInput
    Public ReadOnly Property SourceHeaders As IReadOnlyList(Of SpreadsheetFrameCell)
    Public ReadOnly Property WideSources As SpreadsheetNumericBlocks
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property DenseProjectionAvailable As Boolean
    Public Function Cell(subjectIndex As Integer, treatmentIndex As Integer) As BlockedSubjectCell
        If subjectIndex < 0 OrElse subjectIndex >= Subjects.Count OrElse treatmentIndex < 0 OrElse treatmentIndex >= TreatmentNames.Count Then Throw New ArgumentOutOfRangeException()
        Dim found As BlockedSubjectCell = Nothing
        If slots.TryGetValue(Tuple.Create(subjectIndex, treatmentIndex), found) Then Return found
        Return New BlockedSubjectCell(subjectIndex, treatmentIndex, -1, BlockedResponsePresence.AbsentCombination, Nothing, Nothing, Nothing, Nothing, Nothing)
    End Function
    Public Function CompleteMatrix(Optional binary As Boolean = False) As Double(,)
        If Validation.HasErrors OrElse Not DenseProjectionAvailable OrElse IncludedSubjects.Count < Options.MinimumBlocks OrElse TreatmentNames.Count < Options.MinimumTreatments Then Throw New InvalidOperationException("A bounded, validated complete block projection is unavailable.")
        Dim matrix(IncludedSubjects.Count - 1, TreatmentNames.Count - 1) As Double
        For r = 0 To IncludedSubjects.Count - 1
            For c = 0 To TreatmentNames.Count - 1
                Dim item = Cell(IncludedSubjects(r), c)
                If item.Presence <> BlockedResponsePresence.Present Then Throw New InvalidOperationException("Incomplete blocks cannot enter a complete-data report.")
                Dim value = item.Response.Value
                If binary AndAlso value <> 0 AndAlso value <> 1 Then Throw New ArgumentException("The explicit binary projection requires only zero and one.")
                matrix(r, c) = value
            Next
        Next
        Return matrix
    End Function
End Class
