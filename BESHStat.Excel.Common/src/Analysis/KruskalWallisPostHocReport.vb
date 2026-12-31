Option Explicit On
Option Strict On

Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Friend NotInheritable Class KruskalWallisPostHocReport
    Private Sub New()
    End Sub

    Friend Shared Function Build(result As KruskalWallisPostHocResult, names As String(), counts As Integer(),
                                 cancellation As CancellationToken) As ResultTableOutputModel
        Dim table As New ResultTable
        Dim procedure As String
        Dim adjustment As String
        Dim methodColumns As String()
        Dim adjustmentColumn As Integer
        Select Case result.Options.Method
            Case KruskalWallisPostHocMethod.Dunn
                procedure = "Dunn"
                adjustment = result.Options.Adjustment.Value.ToString()
                methodColumns = {"Pooled mean rank difference (A − B)", "SE", "Z", "Raw p-value", "Adjusted p-value", "Decision"}
                adjustmentColumn = 9
            Case KruskalWallisPostHocMethod.ConoverIman
                procedure = "Conover–Iman"
                adjustment = result.Options.Adjustment.Value.ToString()
                methodColumns = {"Pooled mean rank difference (A − B)", "SE", "t", "df", "Raw p-value", "Adjusted p-value", "Decision"}
                adjustmentColumn = 10
            Case KruskalWallisPostHocMethod.Dscf
                procedure = "Dwass–Steel–Critchlow–Fligner (DSCF)"
                adjustment = "Single-step (built in)"
                methodColumns = {"Pair-local mean rank difference (A − B)", "Zpair", "q", "Simultaneous p-value", "Decision"}
                adjustmentColumn = 8
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(result))
        End Select
        table.AddTitle(procedure & " post hoc | " & adjustment & " | Two-sided | Alpha " &
                       result.Alpha.ToString("R", CultureInfo.InvariantCulture) & " | " &
                       result.FamilySize.ToString(CultureInfo.InvariantCulture) & If(result.FamilySize = 1, " pair", " pairs"))
        If result.FamilyReason IsNot Nothing Then table.AddTitle("Inference unavailable: " & result.FamilyReason)

        If result.Pairs.Count > 0 Then
            Dim headers = {"Group A", "Group B", "n(A)", "n(B)"}.Concat(methodColumns).ToArray()
            table.AddHeaderTopRow(headers)
            Dim body(result.Pairs.Count - 1, headers.Length - 1) As Object
            For row As Integer = 0 To result.Pairs.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim pair = result.Pairs(row)
                body(row, 0) = names(pair.FirstGroup)
                body(row, 1) = names(pair.SecondGroup)
                body(row, 2) = counts(pair.FirstGroup)
                body(row, 3) = counts(pair.SecondGroup)
                body(row, 4) = pair.RankDifference
                If result.Options.Method = KruskalWallisPostHocMethod.Dscf Then
                    body(row, 5) = pair.Statistic
                    body(row, 6) = pair.RangeStatistic
                Else
                    body(row, 5) = pair.StandardError
                    body(row, 6) = pair.Statistic
                    If result.ResidualDegreesOfFreedom.HasValue Then body(row, 7) = result.ResidualDegreesOfFreedom.Value
                    body(row, adjustmentColumn - 2) = WorksheetProbability(pair.RawProbability, pair.RawLogProbability.HasValue)
                End If
                body(row, adjustmentColumn - 1) = WorksheetProbability(pair.FamilyProbability, pair.FamilyLogProbability.HasValue)
                body(row, adjustmentColumn) = Decision(pair, result.FamilyReason)
            Next
            table.SetBody(body)
            ' Only the probability used by the decision receives significance highlighting.
            table.AddPvalueToFormat(adjustmentColumn)
        End If
        Return table.ToOutputModel()
    End Function

    Friend Shared Sub ProjectOmnibusProbabilities(table As ResultTableOutputModel)
        For Each address In table.PvalueCells
            Dim row = table.TitleRows + table.HeaderTopRows + address.BodyRow - 1
            Dim column = table.HeaderLeftColumns + address.BodyColumn - 1
            If TypeOf table.Values(row, column) Is Double Then
                table.Values(row, column) = WorksheetProbability(CDbl(table.Values(row, column)))
            End If
        Next
    End Sub

    Private Shared Function WorksheetProbability(probability As Double?, Optional available As Boolean = False) As Object
        If Not probability.HasValue Then Return If(available, "Below worksheet numeric range", Nothing)
        If probability.Value > 0.0 AndAlso probability.Value < WorksheetOutputPrefix.MinimumExcelProbability Then
            Return "Below worksheet numeric range"
        End If
        Return probability.Value
    End Function

    Private Shared Function Decision(pair As KruskalWallisPair, familyReason As String) As String
        If pair.Reject.HasValue Then Return If(pair.Reject.Value, "Significant", "Not significant")
        Return "Unavailable: " & If(pair.UnavailableReason, familyReason)
    End Function
End Class
