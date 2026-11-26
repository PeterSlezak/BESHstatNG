Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic

''' <summary>A detached, fitted-coefficient, x=0 baseline prediction snapshot.
''' Labels use exact ordinal equality. This class does not fit or change a Cox model.</summary>
Public NotInheritable Class CoxStratifiedPredictionC13
    Private ReadOnly coefficients As Double()
    Private ReadOnly curves As Dictionary(Of String, Double(,))

    Friend Sub New(beta As Double(), baseline As Dictionary(Of Object, Double(,)))
        If beta Is Nothing OrElse beta.Length = 0 Then Throw New ArgumentException("Fitted coefficients are required.")
        coefficients = CType(beta.Clone(), Double())
        For Each value In coefficients
            RequireFinite(value, "coefficient")
        Next
        If baseline Is Nothing OrElse baseline.Count = 0 Then Throw New ArgumentException("A fitted baseline is required.")
        curves = New Dictionary(Of String, Double(,))(StringComparer.Ordinal)
        For Each pair In baseline
            Dim label = TryCast(pair.Key, String)
            If String.IsNullOrWhiteSpace(label) Then Throw New ArgumentException("A nonblank fitted stratum label is required.")
            Dim values = pair.Value
            If values Is Nothing OrElse values.GetLength(0) = 0 OrElse values.GetLength(1) <> 3 Then Throw New ArgumentException("Invalid baseline geometry.")
            Dim previousTime As Double = -1.0R
            Dim previousHazard As Double = 0.0R
            For i As Integer = 0 To values.GetLength(0) - 1
                For j As Integer = 0 To 2
                    RequireFinite(values(i, j), "baseline")
                Next
                If values(i, 0) < 0.0R OrElse values(i, 0) <= previousTime OrElse values(i, 2) < previousHazard Then Throw New ArgumentException("Invalid baseline order.")
                If values(i, 1) < 0.0R OrElse values(i, 1) > 1.0R Then Throw New ArgumentException("Invalid baseline survival.")
                previousTime = values(i, 0)
                previousHazard = values(i, 2)
            Next
            curves.Add(label, CType(values.Clone(), Double(,)))
        Next
    End Sub

    Public Function GetCoefficients() As Double()
        Return CType(coefficients.Clone(), Double())
    End Function

    Public Function GetBaseline(stratum As String) As Double(,)
        Return CType(GetCurve(stratum).Clone(), Double(,))
    End Function

    ''' <summary>One row per subject then supplied time slot. Duplicate and unsorted times
    ''' are retained. Columns: one-based subject, time, H(t|x,s), S(t|x,s).
    ''' x is the expanded fitted design in fitted coefficient order, without centering.</summary>
    Public Function Predict(newX As Double(,), strata As String(), times As Double()) As Double(,)
        If newX Is Nothing OrElse strata Is Nothing OrElse times Is Nothing Then Throw New ArgumentNullException("prediction input")
        Dim n = newX.GetLength(0)
        If n = 0 OrElse newX.GetLength(1) <> coefficients.Length OrElse strata.Length <> n OrElse times.Length = 0 Then Throw New ArgumentException("Prediction input geometry does not match the fitted model.")
        If CLng(n) * times.Length > Integer.MaxValue Then Throw New ArgumentException("Prediction output is too large.")
        For Each time In times
            RequireFinite(time, "time")
            If time < 0.0R Then Throw New ArgumentException("Prediction time must be nonnegative.")
        Next
        Dim output(n * times.Length - 1, 3) As Double
        Dim row As Integer = 0
        For subject As Integer = 0 To n - 1
            Dim curve = GetCurve(strata(subject))
            Dim lp As Double = 0.0R
            For j As Integer = 0 To coefficients.Length - 1
                RequireFinite(newX(subject, j), "covariate")
                lp += newX(subject, j) * coefficients(j)
            Next
            RequireFinite(lp, "linear predictor")
            Dim risk = Math.Exp(lp)
            RequireFinite(risk, "relative risk")
            If risk <= 0.0R Then Throw New ArgumentException("Relative risk is not positively representable.")
            For Each time In times
                Dim hazard As Double = 0.0R
                For i As Integer = 0 To curve.GetLength(0) - 1
                    If curve(i, 0) > time Then Exit For
                    hazard = curve(i, 2)
                Next
                hazard *= risk
                RequireFinite(hazard, "adjusted cumulative hazard")
                output(row, 0) = subject + 1
                output(row, 1) = time
                output(row, 2) = hazard
                output(row, 3) = Math.Exp(-hazard)
                row += 1
            Next
        Next
        Return output
    End Function

    Private Function GetCurve(stratum As String) As Double(,)
        If String.IsNullOrWhiteSpace(stratum) Then Throw New ArgumentException("An explicit nonblank stratum label is required for every subject.")
        Dim curve As Double(,) = Nothing
        If Not curves.TryGetValue(stratum, curve) Then Throw New ArgumentException("Unknown stratum label.")
        Return curve
    End Function

    Private Shared Sub RequireFinite(value As Double, field As String)
        If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw New ArgumentException("Nonfinite " & field & ".")
    End Sub
End Class
