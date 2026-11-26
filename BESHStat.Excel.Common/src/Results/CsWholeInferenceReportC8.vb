Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports BESHStatNG.regression

Namespace ExcelCommon
    ''' <summary>Typed Common inference-table builder; no Excel host dependency.</summary>
    Public NotInheritable Class CsWholeInferenceReportC8
        Private Sub New()
        End Sub

        Public Shared Overloads Function Build(policy As CsWholeInferencePolicyC8, names As String(), rows As List(Of Double()),
                                     alpha As Double) As ResultTable
            Return Build(policy, names, rows, alpha, "NONSHIPPING S5 " & If(policy Is Nothing, String.Empty, policy.Name))
        End Function

        ''' <summary>Uses the supplied report title while preserving the same inference and table cells.</summary>
        Public Shared Overloads Function Build(policy As CsWholeInferencePolicyC8, names As String(), rows As List(Of Double()),
                                               alpha As Double, displayTitle As String) As ResultTable
            If policy Is Nothing OrElse names Is Nothing OrElse rows Is Nothing OrElse
               names.Length <> rows.Count OrElse Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse
               alpha <= 0.0R OrElse alpha >= 1.0R Then Return Nothing
            Dim hypotheses As New List(Of MixedModelLinearHypothesis)()
            For i As Integer = 0 To names.Length - 1
                If rows(i) Is Nothing Then Return Nothing
                hypotheses.Add(New MixedModelLinearHypothesis(names(i), DirectCast(rows(i).Clone(), Double())))
            Next
            Dim table As ResultTable = MixedModelKenwardRogerInference.BuildUnivariateInferenceTable(
                policy.Inference, hypotheses, alpha, displayTitle)
            If table IsNot Nothing Then table.AddFootnote("Approximate Gaussian CS inference at one unchanged existing REML solution; no exact t-law or coverage guarantee.")
            Return table
        End Function
    End Class
End Namespace
