Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Friend NotInheritable Class GeeRangeRoles
    Friend Sub New(cluster As Integer, visit As Integer)
        Me.Cluster = cluster
        Me.Visit = visit
    End Sub

    Friend ReadOnly Property Cluster As Integer
    Friend ReadOnly Property Visit As Integer

    Friend Function CheckColumns(width As Integer, response As Integer, predictors As List(Of Integer),
                                 weight As Integer, offset As Integer, issues As List(Of SpreadsheetValidationIssue)) As Boolean
        If Cluster < 0 OrElse Cluster >= width OrElse Cluster = response OrElse Cluster = weight OrElse
            Cluster = offset OrElse predictors.Contains(Cluster) Then
            issues.Add(New SpreadsheetValidationIssue("gee.cluster.role", SpreadsheetValidationSeverity.Error,
                "Select a separate column for the subject or cluster ID.", "options.cluster"))
            Return False
        End If
        If Visit < -1 OrElse Visit >= width OrElse (Visit >= 0 AndAlso (Visit = response OrElse Visit = Cluster OrElse
            Visit = weight OrElse Visit = offset OrElse predictors.Contains(Visit))) Then
            issues.Add(New SpreadsheetValidationIssue("gee.visit.role", SpreadsheetValidationSeverity.Error,
                "Select a separate visit column or omit the visit role.", "options.visit"))
            Return False
        End If
        Return True
    End Function

    Friend Shared Function ClusterValue(label As SpreadsheetCategoryValue) As Object
        Select Case label.Kind
            Case SpreadsheetCellKind.Number
                Return label.NumberValue
            Case SpreadsheetCellKind.Bool
                Return label.BooleanValue
            Case Else
                Return label.TextValue
        End Select
    End Function

    Friend Shared Function SourceId(cell As SpreadsheetFrameCell) As Integer
        Return If(cell.WorksheetRow > 0, cell.WorksheetRow, cell.SelectedRow)
    End Function
End Class

Friend NotInheritable Class GeeRangeDesign
    Friend Sub New(effects As RegressionEffectModel, cluster As GeeClusterVector, visit As RegressionVector,
                   offsets As RegressionVector, weights As RegressionVector, admitted As Integer,
                   excluded As Integer(), omissions As IReadOnlyList(Of LinearModelOmission))
        Me.Effects = effects
        Me.Cluster = cluster
        Me.Visit = visit
        Me.Offsets = offsets
        Me.Weights = weights
        Me.Admitted = admitted
        Me.Excluded = excluded
        Me.Omissions = omissions
    End Sub

    Friend ReadOnly Property Effects As RegressionEffectModel
    Friend ReadOnly Property Cluster As GeeClusterVector
    Friend ReadOnly Property Visit As RegressionVector
    Friend ReadOnly Property Offsets As RegressionVector
    Friend ReadOnly Property Weights As RegressionVector
    Friend ReadOnly Property Admitted As Integer
    Friend ReadOnly Property Excluded As Integer()
    Friend ReadOnly Property Omissions As IReadOnlyList(Of LinearModelOmission)
End Class
