Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.nonparametric

Namespace ExcelCommon
    ''' <summary>Only the typed Core result supplies Nemenyi inference. No host or ranking logic.</summary>
    Public NotInheritable Class FriedmanNemenyiReport51
        Private Sub New()
        End Sub

        Public Shared Function Create(result As FriedmanNemenyiResult) As List(Of ResultTable)
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim output As New List(Of ResultTable)
            Dim summary As New ResultTable
            summary.AddHeaderTopRow({"Friedman-Nemenyi (asymptotic single-step all-pairs)", "Value"})
            summary.SetBody(New Object(,) {
                {"Method / convention", result.ConventionDescription},
                {"Method ID", result.MethodIdentifier},
                {"Status", result.Status.ToString()},
                {"Admitted complete blocks", result.BlockCount},
                {"Treatments", result.TreatmentCount},
                {"Alpha", result.Alpha},
                {"Range df", "+Infinity (normal range)"},
                {"Range scale s", result.Scale},
                {"SE of mean-rank difference", result.StandardErrorDifference},
                {"Critical q (full range)", result.QCritical},
                {"CD (mean-rank units)", result.CriticalDifference},
                {"Within-block ties", result.HasTies},
                {"No within-block discrimination", result.NoWithinBlockDiscrimination},
                {"Legacy chi-square omnibus available", result.LegacyOmnibusAvailable},
                {"Decision rule", "Absolute mean-rank difference > unrounded CD; equality is not rejected"},
                {"Diagnostic", result.Diagnostic}})
            output.Add(summary)
            If Not result.IsAvailable Then Return output
            Dim pairs As New ResultTable
            Dim body(result.Comparisons.Count - 1, 6) As Object
            For i = 0 To result.Comparisons.Count - 1
                Dim pair = result.Comparisons(i)
                body(i, 0) = DisplayTreatment(pair.FirstTreatment)
                body(i, 1) = DisplayTreatment(pair.SecondTreatment)
                body(i, 2) = pair.MeanRankDifference
                body(i, 3) = pair.AbsoluteMeanRankDifference
                body(i, 4) = pair.Q
                body(i, 5) = pair.AdjustedPValue
                body(i, 6) = If(pair.Reject, "Reject", "Do not reject")
            Next
            pairs.AddHeaderTopRow({"Nemenyi treatment i [ordinal]", "Treatment j [ordinal]", "Mean rank i - j", "Absolute difference", "q (full range)", "Adjusted p (single-step)", "Decision: |difference| > CD"})
            pairs.SetBody(body)
            pairs.AddPvalueToFormat(6)
            output.Add(pairs)
            Return output
        End Function

        Private Shared Function DisplayTreatment(treatment As FriedmanNemenyiTreatment) As String
            Return treatment.Label & " [" & treatment.Ordinal.ToString(CultureInfo.InvariantCulture) & "]"
        End Function
    End Class
End Namespace
