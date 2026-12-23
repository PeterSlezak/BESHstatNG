Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading

''' <summary>One report projection shared by Core, native publication, and Office artifacts.</summary>
Friend NotInheritable Class CoxPhAssumptionReport
    Friend Const Title As String = "Score Test of Proportionality Assumption"
    Friend Shared ReadOnly Headers As String() = {
        "Coefficient", "Time chi-square", "Time p-value", "Log time chi-square", "Log time p-value",
        "Rank time chi-square", "Rank time p-value", "KM chi-square", "KM p-value", "df", "Scope", "Unavailable"}
    Friend Shared ReadOnly ProbabilityColumns As Integer() = {2, 4, 6, 8}

    Friend Sub New(body As Object(,), note As String)
        Me.Body = body
        Me.Note = note
    End Sub

    Friend ReadOnly Property Body As Object(,)
    Friend ReadOnly Property Note As String

    Friend Shared Function Create(assumption As CoxPhAssumption, names As String(),
                                  terms As IReadOnlyList(Of CoxPhTerm), fitTies As TieMethod,
                                  cancellation As CancellationToken) As CoxPhAssumptionReport
        Dim rows As New List(Of CoxPhTerm)
        For i = 0 To names.Length - 1
            rows.Add(New CoxPhTerm(names(i), {i}))
        Next
        If terms IsNot Nothing Then rows.AddRange(terms.Where(Function(term) term.Columns.Length > 1))
        rows.Add(New CoxPhTerm("GLOBAL", Enumerable.Range(0, names.Length).ToArray()))
        Dim body(rows.Count - 1, Headers.Length - 1) As Object
        Dim reasons As New List(Of String)
        For i = 0 To rows.Count - 1
            cancellation.ThrowIfCancellationRequested()
            Dim row = rows(i)
            body(i, 0) = row.Label
            body(i, 10) = If(i = rows.Count - 1, "Global", If(i < names.Length, "Coefficient", "Term"))
            Dim unavailable As New List(Of String)
            For j = 0 To CoxPhAssumption.TransformNames.Count - 1
                Dim test = assumption.Test(j, row.Columns)
                body(i, 2 * j + 1) = test.Statistic
                body(i, 2 * j + 2) = test.Probability
                If test.Statistic.HasValue Then body(i, 9) = row.Columns.Length
                If test.Unavailable IsNot Nothing Then
                    Dim transform = CoxPhAssumption.TransformNames(j)
                    unavailable.Add(transform)
                    Dim warning = transform & " — " & test.Unavailable
                    If Not reasons.Contains(warning) Then reasons.Add(warning)
                End If
            Next
            If unavailable.Count > 0 Then body(i, 11) = String.Join(", ", unavailable)
        Next
        Dim convention = If(fitTies = TieMethod.Exact, "Breslow diagnostic at Exact-fitted coefficients", assumption.Ties.ToString())
        Dim note = "Model-based score information uses the " & convention & " tie convention" &
            ". KM is R's default time transformation. The df applies to the reported chi-square values."
        If terms Is Nothing Then note &= " Authored term assignment is unavailable. Coefficient and GLOBAL tests are shown."
        If reasons.Count > 0 Then note &= " " & String.Join(" ", reasons)
        Return New CoxPhAssumptionReport(body, note)
    End Function
End Class

Friend NotInheritable Class CoxPhTerm
    Friend Sub New(label As String, columns As Integer())
        Me.Label = label
        Me.Columns = columns
    End Sub

    Friend ReadOnly Property Label As String
    Friend ReadOnly Property Columns As Integer()
End Class
