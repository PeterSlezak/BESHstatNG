Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading

Namespace Nca
    Partial Public NotInheritable Class NcaEngine
        Private NotInheritable Class Exposure
            Public Sub New(area As Double?, moment As Double?, status As String)
                Auc = area
                Aumc = moment
                Me.Status = status
            End Sub

            Public ReadOnly Auc As Double?
            Public ReadOnly Aumc As Double?
            Public ReadOnly Status As String
        End Class

        Private NotInheritable Class ExposureSum
            Private total As Double
            Private correction As Double

            Public Sub Add(value As Double?)
                If Not value.HasValue OrElse Not FiniteValue(total).HasValue Then
                    total = Double.NaN
                    Return
                End If
                Dim adjusted = value.Value - correction
                Dim updated = total + adjusted
                correction = (updated - total) - adjusted
                total = updated
            End Sub

            Public ReadOnly Property Value As Double?
                Get
                    Return FiniteValue(total)
                End Get
            End Property
        End Class

        Private Shared Function Integrate(points As IReadOnlyList(Of NcaPoint), start As Double, finish As Double,
                                          integration As NcaIntegration, purpose As String, intervals As List(Of NcaInterval),
                                          cancellation As CancellationToken, origin As NcaOriginEvaluation,
                                          Optional startUncertainty As Double = 0,
                                          Optional finishUncertainty As Double = 0) As Exposure
            ' Use original rows for coincident bounds before testing support. A bound that does
            ' not match a sample still requires a genuine enclosing interval.
            Dim startPoint = NcaTimeBoundary.Match(points, start, startUncertainty)
            Dim finishPoint = NcaTimeBoundary.Match(points, finish, finishUncertainty)
            If startPoint IsNot Nothing Then start = startPoint.Time
            If finishPoint IsNot Nothing Then finish = finishPoint.Time
            If points.Count = 0 OrElse start < points(0).Time OrElse finish > points(points.Count - 1).Time Then
                Return New Exposure(Nothing, Nothing, "outside-observed-support")
            End If
            If start > finish Then Return New Exposure(Nothing, Nothing, "unresolved-interval-boundaries")
            If start = finish Then
                If origin.RejectsMeasuredAnchor AndAlso startPoint Is origin.Point Then
                    Return New Exposure(Nothing, Nothing, origin.Status)
                End If
                Return New Exposure(0, 0, "available")
            End If

            Dim area As New ExposureSum(), moment As New ExposureSum()
            Dim status = "available"
            For i = 1 To points.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim first = points(i - 1), last = points(i)
                If first.Time >= finish Then Exit For
                If last.Time <= start Then Continue For

                Dim fromTime = Math.Max(first.Time, start), toTime = Math.Min(last.Time, finish)
                Dim left = first, right = last
                Dim method = integration, fallback As String = Nothing
                Dim auc As Double? = Nothing, aumc As Double? = Nothing
                Dim intervalStatus = "available"
                Dim rejectedAnchor = origin.RejectsMeasuredAnchor AndAlso first Is origin.Point
                If rejectedAnchor OrElse Double.IsNaN(first.Concentration) OrElse Double.IsNaN(last.Concentration) Then
                    ' Keep observed endpoints in the audit. Clipping and integrating across the
                    ' rejected anchor would invent exposure, so this interval poisons cumulative sums.
                    intervalStatus = If(rejectedAnchor, origin.Status, "invalid-gap")
                    If Not origin.RejectsMeasuredAnchor OrElse status <> origin.Status Then status = intervalStatus
                    If fromTime <> first.Time Then left = New NcaPoint(fromTime, Double.NaN, 0)
                    If toTime <> last.Time Then right = New NcaPoint(toTime, Double.NaN, 0)
                Else
                    method = SelectMethod(integration, first.Concentration, last.Concentration, fallback)
                    left = AtBoundary(first, last, fromTime, method)
                    right = AtBoundary(first, last, toTime, method)
                    IntegrateInterval(left, right, method, auc, aumc)
                    If Not auc.HasValue OrElse Not aumc.HasValue Then intervalStatus = "numeric-limit"
                End If
                area.Add(auc)
                moment.Add(aumc)
                intervals.Add(New NcaInterval(left, right, method, fallback, auc, aumc, area.Value, moment.Value,
                                              purpose, first.Row, last.Row, intervalStatus))
            Next
            If status = "available" AndAlso (Not area.Value.HasValue OrElse Not moment.Value.HasValue) Then status = "numeric-limit"
            Return New Exposure(area.Value, moment.Value, status)
        End Function

        Private Shared Function SelectMethod(requested As NcaIntegration, c0 As Double, c1 As Double,
                                             ByRef fallback As String) As NcaIntegration
            Dim logWanted = requested = NcaIntegration.LogLinear OrElse
                (requested = NcaIntegration.LinearUpLogDown AndAlso c1 < c0)
            If Not logWanted Then Return NcaIntegration.Linear
            If c0 = 0 OrElse c1 = 0 Then
                fallback = "zero-endpoint"
                Return NcaIntegration.Linear
            End If
            Return NcaIntegration.LogLinear
        End Function

        Private Shared Function AtBoundary(first As NcaPoint, last As NcaPoint, time As Double,
                                            method As NcaIntegration) As NcaPoint
            If time = first.Time Then Return first
            If time = last.Time Then Return last
            Dim proportion = (time - first.Time) / (last.Time - first.Time)
            Dim lower = Math.Min(first.Concentration, last.Concentration)
            Dim upper = Math.Max(first.Concentration, last.Concentration)
            Dim fromHigh = If(first.Concentration >= last.Concentration, proportion, 1 - proportion)
            Dim concentration As Double
            If method = NcaIntegration.Linear Then
                concentration = upper - fromHigh * (upper - lower)
                If fromHigh > 0.5 Then
                    Dim fromLow = If(first.Concentration >= last.Concentration, 1 - proportion, proportion)
                    concentration = lower + fromLow * (upper - lower)
                End If
            ElseIf lower = upper Then
                concentration = upper
            Else
                Dim loss = fromHigh * LogDistance(lower, upper)
                concentration = If(loss < 700, upper * Math.Exp(-loss), Math.Exp(Math.Log(upper) - loss))
                concentration = Math.Min(upper, Math.Max(lower, concentration))
            End If
            Return New NcaPoint(time, concentration, 0)
        End Function

        Private Shared Sub IntegrateInterval(first As NcaPoint, last As NcaPoint, method As NcaIntegration,
                                             ByRef auc As Double?, ByRef aumc As Double?)
            Dim duration = last.Time - first.Time
            Dim low = Math.Min(first.Concentration, last.Concentration)
            Dim high = Math.Max(first.Concentration, last.Concentration)
            If high = 0 Then
                auc = 0
                aumc = 0
                Return
            End If

            Dim areaWeight As Double, timeWeight As Double
            If method = NcaIntegration.LogLinear Then
                Dim z = LogDistance(low, high)
                Dim momentWeight As Double
                ExpWeights(z, areaWeight, momentWeight)
                timeWeight = momentWeight / areaWeight
                If first.Concentration < last.Concentration Then timeWeight = 1 - timeWeight
            Else
                Dim ratio = low / high
                areaWeight = (1 + ratio) / 2
                ' The trapezoid of t*C is the area times this concentration-weighted endpoint time.
                timeWeight = If(first.Concentration >= last.Concentration, ratio, 1.0) / (1 + ratio)
            End If

            Dim momentTime = Math.Min(last.Time, first.Time + duration * timeWeight)
            auc = FiniteValue(Product(duration, high, areaWeight))
            aumc = FiniteValue(Product(Math.Max(duration, high) * Math.Min(areaWeight, momentTime),
                                       Math.Min(duration, high), Math.Max(areaWeight, momentTime)))
        End Sub

        Private Shared Function Product(a As Double, b As Double, c As Double) As Double
            If a = 0 OrElse b = 0 OrElse c = 0 Then Return 0
            Dim smallest = Math.Min(a, Math.Min(b, c))
            Dim largest = Math.Max(a, Math.Max(b, c))
            Dim middle = If(a >= Math.Min(b, c) AndAlso a <= Math.Max(b, c), a,
                         If(b >= Math.Min(a, c) AndAlso b <= Math.Max(a, c), b, c))
            Return (smallest * largest) * middle
        End Function

        ' Positive ordered endpoints. The log ratio avoids large ratios and preserves small nonzero slopes.
        Private Shared Function LogDistance(low As Double, high As Double) As Double
            Dim difference = high - low
            If difference > low / 2 Then Return Math.Log(high) - Math.Log(low)

            Dim fraction = difference / low
            If fraction > 0.0001 Then Return Math.Log(1 + fraction)
            Dim symmetric = fraction / (2 + fraction)
            Dim square = symmetric * symmetric
            Return 2 * symmetric * (1 + square * (1.0 / 3 + square / 5))
        End Function

        ' Integral of exp(-z*u) and u*exp(-z*u), for 0 <= u <= 1.
        Private Shared Sub ExpWeights(z As Double, ByRef areaWeight As Double, ByRef momentWeight As Double)
            If z <= 0.125 Then
                Dim term = 1.0
                areaWeight = 1
                momentWeight = 0.5
                For n = 1 To 10
                    term *= -z / n
                    areaWeight += term / (n + 1)
                    momentWeight += term / (n + 2)
                Next
                Return
            End If
            Dim decay = Math.Exp(-z)
            areaWeight = (1 - decay) / z
            momentWeight = (1 - (1 + z) * decay) / (z * z)
        End Sub
    End Class
End Namespace
