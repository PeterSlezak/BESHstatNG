Option Explicit On
Option Strict On
Option Infer On

Imports System

Namespace ExcelCommon
    Public NotInheritable Class CoxStratifiedPredictionReportC13
        Private Sub New()
        End Sub

        ''' <summary>Materializes predictions retaining subject-owned labels and request order.</summary>
        Public Shared Function Create(snapshot As CoxStratifiedPredictionC13, newX As Double(,), strata As String(), times As Double()) As Object(,)
            If snapshot Is Nothing Then Throw New ArgumentNullException(NameOf(snapshot))
            Dim values = snapshot.Predict(newX, strata, times)
            Dim output(values.GetLength(0), 4) As Object
            output(0, 0) = "Subject"
            output(0, 1) = "Stratum"
            output(0, 2) = "Time"
            output(0, 3) = "CumHazard"
            output(0, 4) = "Survival"
            For i As Integer = 0 To values.GetLength(0) - 1
                Dim subject = CInt(values(i, 0))
                output(i + 1, 0) = subject
                output(i + 1, 1) = strata(subject - 1)
                output(i + 1, 2) = values(i, 1)
                output(i + 1, 3) = values(i, 2)
                output(i + 1, 4) = values(i, 3)
            Next
            Return output
        End Function
    End Class
End Namespace
