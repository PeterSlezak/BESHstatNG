Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core

Friend NotInheritable Class MixedModelRangeRoles
    Friend Sub New(subject As Integer, visit As Integer, Optional isLmm As Boolean = False)
        Me.Subject = subject
        Me.Visit = visit
        Me.IsLmm = isLmm
    End Sub

    Friend ReadOnly Property Subject As Integer
    Friend ReadOnly Property Visit As Integer
    Friend ReadOnly Property IsLmm As Boolean
    Friend ReadOnly Property CodePrefix As String
        Get
            Return If(IsLmm, "lmm", "mmrm")
        End Get
    End Property
    Friend Property SubjectName As String
    Friend Property VisitName As String
    Friend Property Subjects As Object()
    Friend Property Visits As Double()
    Friend Property Omissions As IReadOnlyList(Of LinearModelOmission)
    Friend Property Spec As RegressionFormulaDesignSpec
    Friend Property Keys As String()
    Friend Property PredictorColumns As Integer()

    Friend Sub SetOmissions(jointOmissions As LinearModelOmission())
        Omissions = Array.AsReadOnly(jointOmissions)
    End Sub

    Friend Function CheckColumns(width As Integer, outcome As Integer, predictors As List(Of Integer),
                                 issues As List(Of SpreadsheetValidationIssue)) As Boolean
        Dim validVisit = (IsLmm AndAlso Visit = -1) OrElse
                         (Visit >= 0 AndAlso Visit < width AndAlso Visit <> Subject AndAlso Visit <> outcome)
        If Subject >= 0 AndAlso Subject < width AndAlso Subject <> outcome AndAlso Not predictors.Contains(Subject) AndAlso validVisit Then Return True
        issues.Add(New SpreadsheetValidationIssue(CodePrefix & ".roles", SpreadsheetValidationSeverity.Error,
            If(IsLmm, "Choose distinct response and subject columns and, if used, a separate visit column. The subject cannot be a fixed predictor.",
                "Choose distinct outcome, subject and visit columns. Visit can also be a fixed predictor."), "design"))
        Return False
    End Function

    Friend Sub Capture(subjectName As String, visitName As String, subjects As List(Of Object), visits As List(Of Double),
                       omitted As List(Of LinearModelOmission), spec As RegressionFormulaDesignSpec, keys As List(Of String),
                       predictors As List(Of Integer))
        Me.SubjectName = subjectName
        Me.VisitName = visitName
        Me.Subjects = subjects.ToArray()
        Me.Visits = If(Visit < 0, Array.Empty(Of Double)(), visits.ToArray())
        Omissions = omitted.AsReadOnly()
        Me.Spec = spec
        Me.Keys = keys.ToArray()
        PredictorColumns = predictors.ToArray()
    End Sub
End Class
