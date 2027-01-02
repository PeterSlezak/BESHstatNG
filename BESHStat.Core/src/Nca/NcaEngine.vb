Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading

Namespace Nca
    Partial Public NotInheritable Class NcaEngine
        Private Const ConcentrationUnit As String = "mg/L"
        Private Const TimeUnit As String = "h"
        Private Const AucUnit As String = "mg*h/L"
        Private Const AumcUnit As String = "mg*h^2/L"
        Friend Const NonpositiveBolusOrigin As String = "nonpositive-bolus-time-zero"

        Private Sub New()
        End Sub

        ''' <summary>Evaluates a complete, sorted profile prepared in hours, mg/L and mg.</summary>
        Public Shared Function Run(points As IReadOnlyList(Of NcaPoint), options As NcaOptions,
                                   Optional cancellation As CancellationToken = Nothing) As NcaResult
            Return Evaluate(points, options, False, cancellation)
        End Function

        ' Worksheet endpoints independent of dose do not create a regimen.
        Friend Shared Function RunWithoutDose(points As IReadOnlyList(Of NcaPoint), options As NcaOptions,
                                             cancellation As CancellationToken) As NcaResult
            Return Evaluate(points, options, True, cancellation)
        End Function

        Private Shared Function Evaluate(points As IReadOnlyList(Of NcaPoint), options As NcaOptions,
                                         doseFree As Boolean, cancellation As CancellationToken) As NcaResult
            ValidatePreparedProfile(points, options, doseFree, cancellation)
            Dim dose As Double? = If(doseFree, Nothing, CType(options.Dose, Double?))

            Dim peak As NcaPoint = Nothing, latestPeakTime = 0.0, lastIndex = -1
            Dim lastLeadingZero As NcaPoint = Nothing, firstPositive As NcaPoint = Nothing
            Dim cutoff = ResolveCutoff(points, options)
            For i = 0 To points.Count - 1
                cancellation.ThrowIfCancellationRequested()
                Dim point = points(i)
                If point.Time > cutoff Then Exit For
                If Not point.Observed OrElse Double.IsNaN(point.Concentration) Then Continue For

                If peak Is Nothing OrElse point.Concentration > peak.Concentration Then peak = point
                If point.Concentration = peak.Concentration Then latestPeakTime = point.Time
                If point.Concentration > 0 Then
                    lastIndex = i
                    If firstPositive Is Nothing Then firstPositive = point
                ElseIf firstPositive Is Nothing Then
                    lastLeadingZero = point
                End If
            Next

            Dim origin = EvaluateOrigin(points, options)
            Dim integrationPoints = points
            If origin.Point IsNot Nothing AndAlso origin.Point.Row = 0 Then
                Dim augmented As New List(Of NcaPoint)(points.Count + 1) From {origin.Point}
                augmented.AddRange(points)
                integrationPoints = augmented
            End If

            Dim intervals As New List(Of NcaInterval), metrics As New List(Of NcaMetric)
            Dim last = If(lastIndex >= 0, points(lastIndex), Nothing)
            AddMetric(metrics, "cmax", ConcentrationUnit, If(peak Is Nothing, Nothing, CType(peak.Concentration, Double?)), "no-observed-sample")
            AddMetric(metrics, "tmax", TimeUnit, If(peak Is Nothing, Nothing, CType(peak.Time, Double?)), "no-observed-sample")
            AddMetric(metrics, "clast", ConcentrationUnit, If(last Is Nothing, Nothing, CType(last.Concentration, Double?)), "no-quantifiable-sample")
            AddMetric(metrics, "tlast", TimeUnit, If(last Is Nothing, Nothing, CType(last.Time, Double?)), "no-quantifiable-sample")

            Dim observed As Exposure
            If last Is Nothing Then
                observed = New Exposure(Nothing, Nothing, If(origin.RejectsMeasuredAnchor, origin.Status, "no-quantifiable-sample"))
            ElseIf origin.Point Is Nothing AndAlso (integrationPoints.Count = 0 OrElse integrationPoints(0).Time > 0) Then
                observed = New Exposure(Nothing, Nothing, origin.Status)
            Else
                observed = Integrate(integrationPoints, 0, last.Time, options.Integration, "observed", intervals, cancellation, origin)
            End If

            AddMetric(metrics, "auct", AucUnit, observed.Auc, observed.Status)
            AddMetric(metrics, "aumct", AumcUnit, observed.Aumc, observed.Status)
            AddMetric(metrics, "mrtt", TimeUnit, Ratio(observed.Aumc, observed.Auc),
                      If(observed.Status = "available", "zero-exposure", observed.Status))

            If options.Route = NcaRoute.EV Then
                ' A sampling bracket for a possible lag, based on actual observed zeros and positives.
                AddMetric(metrics, "lag-last-zero", TimeUnit,
                          If(lastLeadingZero Is Nothing, Nothing, CType(lastLeadingZero.Time, Double?)), "no-measured-leading-zero")
                AddMetric(metrics, "lag-first-positive", TimeUnit,
                          If(firstPositive Is Nothing, Nothing, CType(firstPositive.Time, Double?)), "no-quantifiable-sample")
            End If

            If options.PartialStart.HasValue Then
                Dim partialEnd = options.PartialEnd.Value
                Dim partialEndUncertainty = options.PartialEndUncertainty
                If options.Cutoff.HasValue AndAlso
                   NcaTimeBoundary.Compare(partialEnd, options.Cutoff.Value, partialEndUncertainty, options.CutoffUncertainty) = 0 Then
                    partialEnd = cutoff
                    partialEndUncertainty = 0
                End If
                Dim partialExposure = Integrate(integrationPoints, options.PartialStart.Value, partialEnd,
                                                options.Integration, "partial", intervals, cancellation, origin,
                                                options.PartialStartUncertainty, partialEndUncertainty)
                AddMetric(metrics, "partial-auc", AucUnit, partialExposure.Auc, partialExposure.Status)
                AddMetric(metrics, "partial-aumc", AumcUnit, partialExposure.Aumc, partialExposure.Status)
            End If

            If options.Cutoff.HasValue Then
                Dim truncated = Integrate(integrationPoints, 0, cutoff, options.Integration, "cutoff", intervals, cancellation, origin)
                AddMetric(metrics, "cutoff-auc", AucUnit, truncated.Auc, truncated.Status)
                AddMetric(metrics, "cutoff-aumc", AumcUnit, truncated.Aumc, truncated.Status)
            End If

            Dim terminal = TerminalFit(points, lastIndex, latestPeakTime, options, cancellation)
            AddMetric(metrics, "lambda-z", "1/h", terminal.LambdaZ, terminal.Status)
            AddMetric(metrics, "half-life", TimeUnit, terminal.HalfLife,
                      If(terminal.LambdaZ.HasValue, "numeric-limit", terminal.Status))
            AddMetric(metrics, "clast-fitted", ConcentrationUnit, terminal.FittedLast,
                      If(terminal.LambdaZ.HasValue, "fitted-last-unavailable", terminal.Status))

            Dim lastTime = If(last Is Nothing, 0, last.Time)
            Dim observedLast As Double? = If(last Is Nothing, Nothing, CType(last.Concentration, Double?))
            AddTail(metrics, "observed", observedLast, lastTime, observed, terminal, options, dose)
            AddTail(metrics, "fitted", terminal.FittedLast, lastTime, observed, terminal, options, dose)

            Dim infusionEnd As Double? = Nothing, infusionRate As Double? = Nothing, endStatus As String = Nothing
            Dim infusionEndPoint As NcaPoint = Nothing
            If options.Route = NcaRoute.Infusion Then
                infusionEnd = options.InfusionDuration
                infusionRate = dose / infusionEnd.Value
                endStatus = InfusionEndStatus(points, options, cutoff, infusionEndPoint)
            End If
            Return New NcaResult(origin.Point, origin.Status, intervals, terminal, metrics, infusionEnd, infusionRate, endStatus,
                                 origin.BasisRows,
                                 If(peak Is Nothing, Nothing, CType(peak.Row, Integer?)),
                                 If(last Is Nothing, Nothing, CType(last.Row, Integer?)), infusionEndPoint)
        End Function

        Private Shared Function ResolveCutoff(points As IReadOnlyList(Of NcaPoint), options As NcaOptions) As Double
            If Not options.Cutoff.HasValue Then Return Double.PositiveInfinity
            Dim point = NcaTimeBoundary.Match(points, options.Cutoff.Value, options.CutoffUncertainty)
            Return If(point Is Nothing, options.Cutoff.Value, point.Time)
        End Function

        Private Shared Function InfusionEndStatus(points As IReadOnlyList(Of NcaPoint), options As NcaOptions,
                                                  cutoff As Double, ByRef endPoint As NcaPoint) As String
            If points.Count = 0 Then Return "infusion-end-outside-analysis"
            Dim infusionEnd = options.InfusionDuration.Value
            Dim matched = NcaTimeBoundary.Match(points, infusionEnd, options.InfusionDurationUncertainty)
            If matched IsNot Nothing Then
                If matched.Time > cutoff Then Return "infusion-end-outside-analysis"
                endPoint = matched
                Return If(matched.Observed AndAlso Not Double.IsNaN(matched.Concentration),
                          "measured-infusion-end", "excluded-infusion-end")
            End If
            If NcaTimeBoundary.Compare(infusionEnd, options.Cutoff.GetValueOrDefault(Double.PositiveInfinity),
                                       options.InfusionDurationUncertainty, options.CutoffUncertainty) > 0 OrElse
                points(points.Count - 1).Time < infusionEnd Then Return "infusion-end-outside-analysis"
            Return "unsampled-infusion-end"
        End Function

        ''' <summary>Inspects time-zero eligibility on a prepared profile, without fitting terminal decay.</summary>
        Public Shared Function EvaluateOrigin(points As IReadOnlyList(Of NcaPoint), options As NcaOptions) As NcaOriginEvaluation
            If points Is Nothing Then Throw New ArgumentNullException(NameOf(points))
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))

            Dim cutoff = ResolveCutoff(points, options)
            If points.Count = 0 OrElse points(0).Time > cutoff Then
                Return New NcaOriginEvaluation(Nothing, "no-observations")
            End If
            Dim first = points(0)
            If first.Time = 0 Then
                If Double.IsNaN(first.Concentration) Then Return New NcaOriginEvaluation(Nothing, "invalid-time-zero-row", first.Row)
                If options.Route = NcaRoute.Bolus AndAlso first.Concentration <= 0 Then
                    Return New NcaOriginEvaluation(first, NonpositiveBolusOrigin, True, first.Row)
                End If
                If options.Origin <> NcaOrigin.Default Then
                    Return New NcaOriginEvaluation(first, "time-zero-replacement-refused", first.Row)
                End If
                Return New NcaOriginEvaluation(first, If(first.Observed, "measured-time-zero", "substituted-time-zero"), first.Row)
            End If

            If options.Route <> NcaRoute.Bolus Then
                If options.Origin <> NcaOrigin.Default Then Return New NcaOriginEvaluation(Nothing, "origin-option-ineligible-for-route")
                Return New NcaOriginEvaluation(New NcaPoint(0, 0, 0), "zero-dose-origin")
            End If

            Select Case options.Origin
                Case NcaOrigin.Supplied
                    If Not FiniteValue(options.SuppliedC0).HasValue OrElse Not (options.SuppliedC0.Value > 0) Then
                        Return New NcaOriginEvaluation(Nothing, "invalid-supplied-c0")
                    End If
                    Return New NcaOriginEvaluation(New NcaPoint(0, options.SuppliedC0.Value, 0), "supplied-c0")
                Case NcaOrigin.FirstSample
                    If Not first.Observed OrElse Not (first.Concentration > 0) Then
                        Return New NcaOriginEvaluation(Nothing, "first-sample-c0-ineligible", first.Row)
                    End If
                    Return New NcaOriginEvaluation(New NcaPoint(0, first.Concentration, 0), "first-sample-c0", first.Row)
                Case NcaOrigin.BackExtrapolated
                    Return BackExtrapolatedOrigin(points, cutoff)
                Case Else
                    Return New NcaOriginEvaluation(Nothing, "bolus-c0-required")
            End Select
        End Function

        Private Shared Function BackExtrapolatedOrigin(points As IReadOnlyList(Of NcaPoint), cutoff As Double) As NcaOriginEvaluation
            Dim first = points(0)
            If points.Count < 2 OrElse points(1).Time > cutoff Then
                Return New NcaOriginEvaluation(Nothing, "back-extrapolation-needs-two-samples", first.Row)
            End If
            Dim second = points(1)
            If Not first.Observed OrElse Not second.Observed OrElse
                Not (first.Concentration > second.Concentration AndAlso second.Concentration > 0) Then
                Return New NcaOriginEvaluation(Nothing, "back-extrapolation-needs-declining-positive-samples", first.Row, second.Row)
            End If

            Dim timeRatio = first.Time / (second.Time - first.Time)
            Dim rise = timeRatio * LogDistance(second.Concentration, first.Concentration)
            Dim c0 = If(rise < 700, first.Concentration * Math.Exp(rise), Math.Exp(Math.Log(first.Concentration) + rise))
            If Not FiniteValue(c0).HasValue Then
                Return New NcaOriginEvaluation(Nothing, "back-extrapolation-numeric-limit", first.Row, second.Row)
            End If
            Return New NcaOriginEvaluation(New NcaPoint(0, c0, 0), "back-extrapolated-c0", first.Row, second.Row)
        End Function

        Private Shared Sub AddTail(metrics As List(Of NcaMetric), suffix As String, concentration As Double?,
                                   time As Double, observed As Exposure, terminal As NcaTerminal, options As NcaOptions,
                                   dose As Double?)
            Dim failure As String
            Dim tailAuc As Double? = Nothing, tailAumc As Double? = Nothing
            If Not terminal.LambdaZ.HasValue Then
                failure = terminal.Status
            ElseIf Not concentration.HasValue Then
                failure = "fitted-last-unavailable"
            Else
                Dim lambda = terminal.LambdaZ.Value
                Dim area = concentration.Value / lambda
                Dim timeMoment = If(area = 0 AndAlso time > 1, concentration.Value * (time / lambda), area * time)
                tailAuc = FiniteValue(area)
                tailAumc = FiniteValue(timeMoment + area / lambda)
                failure = "numeric-limit"
            End If

            Dim auc = Sum(observed.Auc, tailAuc), aumc = Sum(observed.Aumc, tailAumc)
            Dim areaStatus = If(observed.Auc.HasValue, failure, observed.Status)
            Dim momentStatus = If(observed.Aumc.HasValue, failure, observed.Status)
            Dim rawMrt = Ratio(aumc, auc)
            Dim mrt = rawMrt
            Dim mrtStatus = If(Not auc.HasValue, areaStatus, momentStatus)
            If options.Route = NcaRoute.Infusion AndAlso rawMrt.HasValue Then
                Dim corrected = rawMrt.Value - options.InfusionDuration.Value / 2
                If corrected > 0 Then
                    mrt = corrected
                Else
                    mrt = Nothing
                    mrtStatus = "nonpositive-adjusted-mrt"
                End If
            End If
            AddMetric(metrics, "auc-extrap-fraction-" & suffix, "1", Ratio(tailAuc, auc), areaStatus)
            AddMetric(metrics, "aumc-extrap-fraction-" & suffix, "1", Ratio(tailAumc, aumc), momentStatus)
            AddMetric(metrics, "auc-inf-" & suffix, AucUnit, auc, areaStatus)
            AddMetric(metrics, "aumc-inf-" & suffix, AumcUnit, aumc, momentStatus)
            AddMetric(metrics, "mrt-raw-" & suffix, TimeUnit, rawMrt, If(Not auc.HasValue, areaStatus, momentStatus))
            AddMetric(metrics, "mrt-inf-" & suffix, TimeUnit, mrt, mrtStatus)

            If Not dose.HasValue Then Return
            Dim clearance = Ratio(dose, auc)
            Dim volume = Ratio(clearance, terminal.LambdaZ)
            Dim vss As Double? = Nothing
            Dim vssStatus = "route-not-applicable"
            If options.Route <> NcaRoute.EV Then
                vssStatus = If(Not clearance.HasValue, areaStatus, mrtStatus)
                If clearance.HasValue AndAlso mrt.HasValue Then vss = FiniteValue(clearance.Value * mrt.Value)
            End If

            AddMetric(metrics, "cl-" & suffix, "L/h", clearance, areaStatus)
            AddMetric(metrics, "vz-" & suffix, "L", volume, areaStatus)
            AddMetric(metrics, "vss-" & suffix, "L", vss, vssStatus)
        End Sub

        Private Shared Sub ValidatePreparedProfile(points As IReadOnlyList(Of NcaPoint), options As NcaOptions, doseFree As Boolean,
                                                   cancellation As CancellationToken)
            If points Is Nothing Then Throw New ArgumentNullException(NameOf(points))
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))
            If Not System.Enum.IsDefined(GetType(NcaRoute), options.Route) OrElse
                Not System.Enum.IsDefined(GetType(NcaOrigin), options.Origin) OrElse
                Not System.Enum.IsDefined(GetType(NcaIntegration), options.Integration) Then
                Throw New ArgumentException("Unsupported NCA option.", NameOf(options))
            End If
            If Not doseFree AndAlso (Not FiniteValue(options.Dose).HasValue OrElse options.Dose <= 0) Then
                Throw New ArgumentException("A finite positive normalized dose is required.", NameOf(options))
            End If
            If options.Route = NcaRoute.Infusion Then
                If Not FiniteValue(options.InfusionDuration).HasValue OrElse options.InfusionDuration.Value <= 0 Then
                    Throw New ArgumentException("A finite positive infusion duration is required.", NameOf(options))
                End If
                If Not doseFree Then
                    Dim rate = options.Dose / options.InfusionDuration.Value
                    If Not FiniteValue(rate).HasValue OrElse rate <= 0 Then
                        Throw New ArgumentException("The normalized infusion rate is outside numerical limits.", NameOf(options))
                    End If
                End If
            End If
            If options.Cutoff.HasValue AndAlso Not NonnegativeFinite(options.Cutoff.Value) Then
                Throw New ArgumentException("The analysis cutoff must be finite and nonnegative.", NameOf(options))
            End If
            If options.PartialStart.HasValue <> options.PartialEnd.HasValue OrElse
                (options.PartialStart.HasValue AndAlso
                (Not NonnegativeFinite(options.PartialStart.Value) OrElse Not NonnegativeFinite(options.PartialEnd.Value) OrElse
                 options.PartialStart.Value >= options.PartialEnd.Value OrElse
                 NcaTimeBoundary.Compare(options.PartialEnd.Value, options.Cutoff.GetValueOrDefault(Double.PositiveInfinity),
                                         options.PartialEndUncertainty, options.CutoffUncertainty) > 0)) Then
                Throw New ArgumentException("The partial interval must be increasing and within the analysis cutoff.", NameOf(options))
            End If

            Dim previous = -1.0, rows As New HashSet(Of Integer)
            For Each sample In points
                cancellation.ThrowIfCancellationRequested()
                If sample Is Nothing OrElse Not NonnegativeFinite(sample.Time) OrElse sample.Time <= previous OrElse
                    sample.Row <= 0 OrElse Not rows.Add(sample.Row) OrElse
                    (Not Double.IsNaN(sample.Concentration) AndAlso Not NonnegativeFinite(sample.Concentration)) Then
                    Throw New ArgumentException("The profile must be prepared with distinct physical rows and increasing postdose times.", NameOf(points))
                End If
                previous = sample.Time
            Next
        End Sub

        Private Shared Sub AddMetric(metrics As List(Of NcaMetric), id As String, unit As String, value As Double?, status As String)
            metrics.Add(New NcaMetric(id, unit, value, status))
        End Sub

        Private Shared Function Ratio(numerator As Double?, denominator As Double?) As Double?
            If Not numerator.HasValue OrElse Not denominator.HasValue OrElse denominator.Value <= 0 Then Return Nothing
            Return FiniteValue(numerator.Value / denominator.Value)
        End Function

        Private Shared Function Sum(first As Double?, second As Double?) As Double?
            If Not first.HasValue OrElse Not second.HasValue Then Return Nothing
            Return FiniteValue(first.Value + second.Value)
        End Function

        Private Shared Function NonnegativeFinite(value As Double) As Boolean
            Return value >= 0 AndAlso Not Double.IsInfinity(value)
        End Function

        Friend Shared Function FiniteValue(value As Double?) As Double?
            If Not value.HasValue OrElse Double.IsNaN(value.Value) OrElse Double.IsInfinity(value.Value) Then Return Nothing
            Return value
        End Function
    End Class
End Namespace
