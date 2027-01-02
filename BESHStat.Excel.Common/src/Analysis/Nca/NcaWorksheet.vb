Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Nca

Namespace Nca
    Public NotInheritable Partial Class NcaWorksheet
        Private Sub New()
        End Sub

        Public Shared Function Validate(capture As NcaCapture, options As NcaWorksheetOptions,
                                        Optional cancellation As CancellationToken = Nothing) As NcaValidation
            Return PrepareCapture(capture, options, False, cancellation)
        End Function

        Friend Shared Function PrepareCapture(capture As NcaCapture, options As NcaWorksheetOptions,
                                              doseFree As Boolean, cancellation As CancellationToken) As NcaValidation
            If capture Is Nothing Then Throw New ArgumentNullException(NameOf(capture))
            If options Is Nothing Then Throw New ArgumentNullException(NameOf(options))

            Dim profiles As New List(Of NcaPreparedProfile)
            Dim report As New Func(Of String, NcaValidation)(
                Function(status) New NcaValidation(capture.Source, capture.HasHeader, status,
                    If(status = "available", profiles, New List(Of NcaPreparedProfile))))
            If Not capture.Complete Then Return report("incomplete-capture")
            If capture.Rows Is Nothing OrElse capture.Rows.Length = 0 Then Return report("no-observations")

            Dim timeFactor = Scale(options.TimeUnit, {"h", "min", "s", "d"}, {1.0, 1.0 / 60, 1.0 / 3600, 24.0})
            Dim concentrationFactor = Scale(options.ConcentrationUnit, {"mg/L", "ug/mL", "ng/mL", "g/L", "ug/L"},
                                             {1.0, 1.0, 0.001, 1000.0, 0.001})
            Dim doseFactor = Scale(options.DoseUnit, {"mg", "g", "ug"}, {1.0, 1000.0, 0.001})
            If timeFactor = 0 OrElse concentrationFactor = 0 OrElse doseFactor = 0 Then Return report("unsupported-units")
            If Not System.Enum.IsDefined(GetType(NcaRoute), options.Route) OrElse
               Not System.Enum.IsDefined(GetType(NcaIntegration), options.Integration) OrElse
               Not System.Enum.IsDefined(GetType(NcaOrigin), options.Origin) Then Return report("invalid-options")
            If options.Route <> NcaRoute.Bolus AndAlso options.Origin <> NcaOrigin.Default Then Return report("origin-route")
            If options.SuppliedC0.HasValue AndAlso options.Origin <> NcaOrigin.Supplied Then Return report("origin-value-unused")
            If Not ValidOptional(options.Lloq, concentrationFactor, 0) OrElse
               Not ValidOptional(options.SuppliedC0, concentrationFactor, 0) OrElse
               Not ValidOptional(options.Cutoff, timeFactor, 0) OrElse
               Not ValidOptional(options.PartialStart, timeFactor, 0) OrElse
               Not ValidOptional(options.PartialEnd, timeFactor, 0) OrElse
               options.PartialStart.HasValue <> options.PartialEnd.HasValue OrElse
               (options.PartialStart.HasValue AndAlso options.PartialStart.Value * timeFactor >= options.PartialEnd.Value * timeFactor) OrElse
               (options.PartialEnd.HasValue AndAlso options.Cutoff.HasValue AndAlso
                NcaTimeBoundary.Compare(options.PartialEnd.Value * timeFactor, options.Cutoff.Value * timeFactor,
                    NcaTimeBoundary.ScaleUncertainty(options.PartialEnd.Value, timeFactor),
                    NcaTimeBoundary.ScaleUncertainty(options.Cutoff.Value, timeFactor)) > 0) Then
                Return report("invalid-options")
            End If

            Dim lookup As New Dictionary(Of Tuple(Of Object, Object, Object, Object), NcaPreparedProfile)
            Dim rows As New HashSet(Of Integer)
            Dim columns = If(options.Keyed, capture.ProfileColumns, Nothing)
            Dim needPeriod = options.Keyed AndAlso If(columns Is Nothing, HasRole(capture.Rows, Function(row) row.Period), columns.Period > 0)
            Dim needTreatment = options.Keyed AndAlso If(columns Is Nothing, HasRole(capture.Rows, Function(row) row.Treatment), columns.Treatment > 0)
            Dim needAnalyte = options.Keyed AndAlso If(columns Is Nothing, HasRole(capture.Rows, Function(row) row.Analyte), columns.Analyte > 0)
            For Each source In capture.Rows
                cancellation.ThrowIfCancellationRequested()
                If source Is Nothing OrElse source.Row <= 0 OrElse Not rows.Add(source.Row) Then Return report("invalid-source-row")

                Dim subject = If(columns IsNot Nothing AndAlso columns.Subject = 0, Nothing, Scalar(source.Subject))
                Dim period = If(columns IsNot Nothing AndAlso Not needPeriod, Nothing, Scalar(source.Period))
                Dim treatment = If(columns IsNot Nothing AndAlso Not needTreatment, Nothing, Scalar(source.Treatment))
                Dim analyte = If(columns IsNot Nothing AndAlso Not needAnalyte, Nothing, Scalar(source.Analyte))
                If Not Identity(subject, options.Keyed) Then
                    Return GroupingFailure(capture, source, NcaGroupingRole.Subject, If(columns?.Subject, 0))
                End If
                If Not Identity(period, needPeriod) Then
                    Return GroupingFailure(capture, source, NcaGroupingRole.Period, If(columns?.Period, 0))
                End If
                If Not Identity(treatment, needTreatment) Then
                    Return GroupingFailure(capture, source, NcaGroupingRole.Treatment, If(columns?.Treatment, 0))
                End If
                If Not Identity(analyte, needAnalyte) Then
                    Return GroupingFailure(capture, source, NcaGroupingRole.Analyte, If(columns?.Analyte, 0))
                End If
                Dim key = Tuple.Create(BlankToNothing(subject), BlankToNothing(period),
                                       BlankToNothing(treatment), BlankToNothing(analyte))
                Dim profile As NcaPreparedProfile = Nothing
                If Not lookup.TryGetValue(key, profile) Then
                    If Not options.Keyed AndAlso profiles.Count <> 0 Then Return report("ambiguous-profile-key")
                    profile = New NcaPreparedProfile With {
                        .Key = key, .TimeUnit = options.TimeUnit, .DoseUnit = options.DoseUnit,
                        .ConcentrationUnit = options.ConcentrationUnit, .TimeFactor = timeFactor,
                        .ConcentrationFactor = concentrationFactor, .DoseFactor = doseFactor
                    }
                    lookup.Add(key, profile)
                    profiles.Add(profile)
                End If
                Dim row = source.Snapshot()
                row.Time = Scalar(row.Time)
                row.Concentration = Scalar(row.Concentration)
                row.Dose = Scalar(row.Dose)
                row.DoseTime = Scalar(row.DoseTime)
                row.InfusionDuration = Scalar(row.InfusionDuration)
                row.InfusionRate = Scalar(row.InfusionRate)
                row.Sequence = Scalar(row.Sequence)
                row.DoseEvent = Scalar(row.DoseEvent)
                row.Terminal = Scalar(row.Terminal)
                profile.Samples.Add(New NcaPreparedSample With {.Source = row})
            Next

            For Each profile In profiles
                cancellation.ThrowIfCancellationRequested()
                Prepare(profile, options, doseFree, cancellation)
            Next
            Return report("available")
        End Function

        Private Shared Function GroupingFailure(capture As NcaCapture, source As NcaSourceRow,
                                                role As NcaGroupingRole, column As Integer) As NcaValidation
            Dim address = If(String.IsNullOrWhiteSpace(source.Address),
                             source.Row.ToString(CultureInfo.InvariantCulture), source.Address)
            If column > 0 AndAlso source.Row <= SpreadsheetRangeAddress.ExcelMaxRows Then
                Dim cell = SpreadsheetRangeAddress.ColumnLetters(column) & source.Row.ToString(CultureInfo.InvariantCulture)
                Dim qualified = SpreadsheetRangeAddress.Parse(cell, capture.ProfileColumns.WorksheetName)
                qualified.Address = cell
                address = qualified.QualifiedAddress
            End If
            Return New NcaValidation(capture.Source, capture.HasHeader, "ambiguous-profile-key",
                                     New List(Of NcaPreparedProfile), role, address)
        End Function

        Public Shared Function Run(validation As NcaValidation, Optional cancellation As CancellationToken = Nothing,
                                   Optional progress As Action(Of Integer, Integer) = Nothing) As NcaWorksheetResult
            If validation Is Nothing Then Throw New ArgumentNullException(NameOf(validation))
            If Not validation.CanRun Then Throw New InvalidOperationException("NCA requires eligible validated input.")
            Dim results As New List(Of NcaResult)
            For Each profile In validation.Prepared
                cancellation.ThrowIfCancellationRequested()
                Dim result As NcaResult = Nothing
                If profile.Status = "eligible" Then result = NcaEngine.Run(profile.Points, profile.Options, cancellation)
                results.Add(result)
                progress?.Invoke(results.Count, validation.Prepared.Count)
            Next
            Return New NcaWorksheetResult(validation, results)
        End Function

        Private Shared Sub Prepare(profile As NcaPreparedProfile, options As NcaWorksheetOptions,
                                   doseFree As Boolean, cancellation As CancellationToken)
            Dim dose = options.Dose
            Dim doseTime = options.DoseTime
            Dim duration = options.InfusionDuration
            Dim rate = options.InfusionRate
            Dim sequence As Object = Nothing
            Dim eventId As Object = Nothing
            For Each sample In profile.Samples
                Dim row = sample.Source
                Dim consistentDose = MergeQuantity(dose, row.Dose)
                Dim consistentTime = MergeQuantity(doseTime, row.DoseTime)
                Dim consistentDuration = MergeQuantity(duration, row.InfusionDuration)
                Dim consistentRate = MergeQuantity(rate, row.InfusionRate)
                Dim consistentSequence = MergeIdentity(sequence, row.Sequence)
                Dim consistentEvent = MergeIdentity(eventId, row.DoseEvent)
                If Not consistentTime OrElse Not consistentEvent Then
                    sample.Status = "ambiguous-dose-event"
                    profile.Status = sample.Status
                ElseIf Not consistentDose OrElse Not consistentDuration OrElse Not consistentRate OrElse Not consistentSequence Then
                    sample.Status = "inconsistent-profile-metadata"
                    profile.Status = sample.Status
                End If
            Next

            Dim originTime = doseTime.GetValueOrDefault()
            Dim doseMg As Double? = dose * profile.DoseFactor
            Dim durationHours As Double? = duration * profile.TimeFactor
            Dim rateMgPerHour As Double? = (rate * profile.DoseFactor) / profile.TimeFactor
            profile.OriginalDose = dose
            profile.OriginalDuration = duration
            profile.OriginalRate = rate
            profile.Lloq = options.Lloq
            profile.DoseTime = originTime
            profile.Sequence = sequence
            profile.EventId = eventId

            Dim regimenStatus = ""
            If (Not doseFree AndAlso Not Positive(doseMg)) OrElse Not Finite(originTime) Then
                regimenStatus = "invalid-dose"
            ElseIf options.Route = NcaRoute.Infusion Then
                If (durationHours.HasValue AndAlso Not Positive(durationHours)) OrElse
                   (rateMgPerHour.HasValue AndAlso Not Positive(rateMgPerHour)) Then
                    regimenStatus = "invalid-infusion"
                Else
                    If Not durationHours.HasValue AndAlso rateMgPerHour.HasValue Then durationHours = doseMg / rateMgPerHour
                    If Not Positive(durationHours) OrElse (Not doseFree AndAlso Not Positive(doseMg / durationHours)) Then
                        regimenStatus = "invalid-infusion"
                    ElseIf rateMgPerHour.HasValue AndAlso Math.Abs((doseMg.Value / durationHours.Value) / rateMgPerHour.Value - 1) > 0.000000001 Then
                        regimenStatus = "infusion-rate-disagrees"
                    End If
                End If
            ElseIf duration.HasValue OrElse rate.HasValue Then
                regimenStatus = "infusion-metadata-on-noninfusion"
            End If
            If profile.Status = "eligible" AndAlso regimenStatus.Length <> 0 Then profile.Status = regimenStatus

            Dim points As New List(Of NcaPoint)
            Dim terminalRows As New List(Of Integer)
            Dim times As New HashSet(Of Double)
            Dim previous = Double.NegativeInfinity
            Dim invalidTime = False
            Dim invalidTerminal = False
            Dim duplicates = False
            For Each sample In profile.Samples
                cancellation.ThrowIfCancellationRequested()
                Dim rawTime = sample.Source.Time
                Dim rawC = sample.Source.Concentration
                Dim timeStatus = NumberStatus(rawTime)
                Dim concentrationStatus = NumberStatus(rawC)
                Dim t As Double
                Dim actualTime As Double
                If timeStatus = "available" Then
                    actualTime = Convert.ToDouble(rawTime, CultureInfo.InvariantCulture)
                    t = (actualTime - originTime) * profile.TimeFactor
                    If Finite(t) Then
                        sample.RelativeTime = t
                    Else
                        timeStatus = "nonfinite"
                    End If
                End If
                If timeStatus <> "available" Then
                    invalidTime = True
                    sample.Error = TryCast(rawTime, SpreadsheetExcelErrorValue)
                    If sample.Status Is Nothing Then sample.Status = "time-" & timeStatus
                    Continue For
                End If

                Dim c As Double = Double.NaN
                If concentrationStatus = "available" Then
                    Dim originalC = Convert.ToDouble(rawC, CultureInfo.InvariantCulture)
                    Dim normalized = originalC * profile.ConcentrationFactor
                    If Not Finite(normalized) OrElse (normalized = 0 AndAlso originalC <> 0) Then
                        concentrationStatus = "nonfinite"
                    Else
                        sample.NormalizedConcentration = normalized
                        If normalized < 0 Then
                            concentrationStatus = "negative"
                        ElseIf normalized > 0 AndAlso originalC < options.Lloq.GetValueOrDefault() Then
                            concentrationStatus = "below-quantification"
                        Else
                            c = normalized
                            If c = 0 Then concentrationStatus = "zero"
                        End If
                    End If
                End If

                sample.ConcentrationStatus = concentrationStatus
                sample.Error = TryCast(rawC, SpreadsheetExcelErrorValue)
                If sample.Status Is Nothing Then sample.Status = If(t < 0, "predose", concentrationStatus)
                If options.ManualTerminal Then
                    Dim flag = sample.Source.Terminal
                    If TypeOf flag Is Boolean Then
                        sample.Terminal = DirectCast(flag, Boolean)
                    ElseIf NumberStatus(flag) = "available" Then
                        Dim number = Convert.ToDouble(flag, CultureInfo.InvariantCulture)
                        sample.Terminal = number = 1
                        If number <> 0 AndAlso number <> 1 Then
                            invalidTerminal = True
                            sample.TerminalInputStatus = "invalid-manual-mark"
                        End If
                    ElseIf Not IsBlank(flag) Then
                        invalidTerminal = True
                        sample.TerminalInputStatus = "invalid-manual-mark"
                    End If
                    If sample.Terminal Then terminalRows.Add(sample.Source.Row)
                End If

                If t < 0 Then Continue For
                If Not times.Add(t) Then
                    duplicates = True
                    sample.Status = "duplicate-time"
                End If
                If previous > t Then profile.Reordered = True
                previous = t
                points.Add(New NcaPoint(t, c, sample.Source.Row,
                    timeUncertainty:=NcaTimeBoundary.RelativeUncertainty(actualTime, originTime, profile.TimeFactor)))
            Next

            profile.Points = points.OrderBy(Function(point) point.Time).ToArray()
            Dim cutoffHours As Double? = options.Cutoff * profile.TimeFactor
            Dim cutoffUncertainty = BoundaryUncertainty(options.Cutoff, profile.TimeFactor)
            If profile.Status = "eligible" Then
                If invalidTime Then
                    profile.Status = "unknown-sample-time"
                ElseIf duplicates Then
                    profile.Status = "duplicate-time"
                Else
                    Dim lastTime = cutoffHours.GetValueOrDefault(Double.PositiveInfinity)
                    If cutoffHours.HasValue Then
                        Dim matched = NcaTimeBoundary.Match(profile.Points, lastTime, cutoffUncertainty)
                        If matched IsNot Nothing Then lastTime = matched.Time
                    End If
                    If Not profile.Points.Any(Function(point) point.Time <= lastTime AndAlso point.Concentration >= 0) Then
                        profile.Status = "no-usable-sample"
                    End If
                End If
            End If
            If invalidTerminal Then terminalRows.Clear()
            Dim terminalLookup = New HashSet(Of Integer)(terminalRows)
            Dim sortedManual = profile.Points.Where(Function(point) terminalLookup.Contains(point.Row)).
                Select(Function(point) point.Row).ToList()
            Dim includedRows As New HashSet(Of Integer)(sortedManual)
            sortedManual.AddRange(terminalRows.Where(Function(row) Not includedRows.Contains(row)))

            Dim durationUncertainty = BoundaryUncertainty(duration, profile.TimeFactor)
            If Not duration.HasValue AndAlso Positive(durationHours) AndAlso dose.HasValue AndAlso rate.HasValue Then
                durationUncertainty = NcaTimeBoundary.DerivedDurationUncertainty(dose.Value, profile.DoseFactor,
                                                                                 rate.Value, profile.TimeFactor)
            End If
            profile.Options = New NcaOptions With {
                .Route = options.Route, .Integration = options.Integration, .Origin = options.Origin,
                .Dose = doseMg.GetValueOrDefault(), .InfusionDuration = durationHours,
                .SuppliedC0 = options.SuppliedC0 * profile.ConcentrationFactor,
                .InfusionDurationUncertainty = durationUncertainty,
                .Cutoff = cutoffHours, .CutoffUncertainty = cutoffUncertainty,
                .PartialStart = options.PartialStart * profile.TimeFactor,
                .PartialStartUncertainty = BoundaryUncertainty(options.PartialStart, profile.TimeFactor),
                .PartialEnd = options.PartialEnd * profile.TimeFactor,
                .PartialEndUncertainty = BoundaryUncertainty(options.PartialEnd, profile.TimeFactor),
                .TerminalRows = If(options.ManualTerminal, sortedManual.ToArray(), Nothing)
            }
        End Sub

        Private Shared Function BoundaryUncertainty(value As Double?, factor As Double) As Double
            Return If(value.HasValue, NcaTimeBoundary.ScaleUncertainty(value.GetValueOrDefault(), factor), 0.0R)
        End Function

        Private Shared Function Scalar(value As Object) As Object
            Dim cell = TryCast(value, SpreadsheetCellValue)
            If cell Is Nothing Then Return value
            Select Case cell.Kind
                Case SpreadsheetCellKind.Blank : Return Nothing
                Case SpreadsheetCellKind.Number : Return cell.NumberValue
                Case SpreadsheetCellKind.Text : Return cell.TextValue
                Case SpreadsheetCellKind.Bool : Return cell.BooleanValue
                Case SpreadsheetCellKind.CellError
                    Return New SpreadsheetExcelErrorValue(cell.TextValue, cell.NativeErrorCode)
                Case Else : Return cell
            End Select
        End Function

        Private Shared Function NumberStatus(value As Object) As String
            If IsBlank(value) Then Return "missing"
            If TypeOf value Is SpreadsheetExcelErrorValue Then Return "cell-error"
            If value.GetType().IsEnum Then Return "nonnumeric"
            Select Case Type.GetTypeCode(value.GetType())
                Case TypeCode.Double, TypeCode.Single, TypeCode.Decimal,
                     TypeCode.Byte, TypeCode.SByte, TypeCode.Int16, TypeCode.UInt16,
                     TypeCode.Int32, TypeCode.UInt32, TypeCode.Int64, TypeCode.UInt64
                    Return If(Finite(Convert.ToDouble(value, CultureInfo.InvariantCulture)), "available", "nonfinite")
                Case Else : Return "nonnumeric"
            End Select
        End Function

        Private Shared Function BlankToNothing(value As Object) As Object
            Return If(IsBlank(value), Nothing, value)
        End Function

        Private Shared Function IsBlank(value As Object) As Boolean
            Return value Is Nothing OrElse (TypeOf value Is String AndAlso DirectCast(value, String).Length = 0)
        End Function

        Private Shared Function Identity(value As Object, required As Boolean) As Boolean
            If IsBlank(value) Then Return Not required
            If TypeOf value Is String Then Return Not String.IsNullOrWhiteSpace(DirectCast(value, String))
            Return TypeOf value Is Boolean OrElse NumberStatus(value) = "available"
        End Function

        Private Shared Function HasRole(rows As NcaSourceRow(), role As Func(Of NcaSourceRow, Object)) As Boolean
            Return rows.Any(Function(row) row IsNot Nothing AndAlso Not IsBlank(Scalar(role(row))))
        End Function

        Private Shared Function MergeQuantity(ByRef current As Double?, value As Object) As Boolean
            If IsBlank(value) Then Return True
            If NumberStatus(value) <> "available" Then Return False
            Dim candidate = Convert.ToDouble(value, CultureInfo.InvariantCulture)
            If current.HasValue Then Return current.Value.Equals(candidate)
            current = candidate
            Return True
        End Function

        Private Shared Function MergeIdentity(ByRef current As Object, value As Object) As Boolean
            If IsBlank(value) Then Return True
            If Not Identity(value, False) Then Return False
            If current IsNot Nothing Then Return Object.Equals(current, value)
            current = value
            Return True
        End Function

        Private Shared Function Scale(unit As String, names As String(), factors As Double()) As Double
            Dim normalized = If(unit, "").Replace("µ", "u").Replace("μ", "u")
            Dim index = Array.FindIndex(names, Function(name) String.Equals(name, normalized, StringComparison.OrdinalIgnoreCase))
            Return If(index < 0, 0.0, factors(index))
        End Function

        Private Shared Function ValidOptional(value As Double?, scale As Double, minimum As Double) As Boolean
            Return Not value.HasValue OrElse (Finite(value.Value * scale) AndAlso value.Value >= minimum)
        End Function

        Private Shared Function Positive(value As Double?) As Boolean
            Return value.HasValue AndAlso value.Value > 0 AndAlso Finite(value.Value)
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsInfinity(value) AndAlso Not Double.IsNaN(value)
        End Function
    End Class
End Namespace
