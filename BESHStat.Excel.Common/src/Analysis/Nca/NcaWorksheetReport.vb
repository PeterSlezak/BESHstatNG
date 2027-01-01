Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core

Namespace Nca
    Partial Public NotInheritable Class NcaWorksheet
        Public Shared Function ValidationReport(validation As NcaValidation, Optional slovak As Boolean = False) As OutputDocument
            Return Report(validation, Nothing, slovak)
        End Function

        Public Shared Function AnalysisReport(result As NcaWorksheetResult, Optional slovak As Boolean = False) As OutputDocument
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Return Report(result.Validation, result, slovak)
        End Function

        Private Shared Function Report(validation As NcaValidation, result As NcaWorksheetResult, sk As Boolean) As OutputDocument
            If validation Is Nothing Then Throw New ArgumentNullException(NameOf(validation))
            Dim artifacts As New List(Of OutputArtifact)
            Dim summary As New List(Of Object())
            Dim samples As New List(Of Object())
            Dim metrics As New List(Of Object())
            Dim intervals As New List(Of Object())
            Dim terminal As New List(Of Object())
            Dim candidates As New List(Of Object())
            Dim regimen As New List(Of Object())
            Dim warnings As New List(Of OutputDiagnosticArtifact)
            Dim summaryMetrics = {"cmax", "tmax", "clast", "tlast", "auct", "aumct", "mrtt", "lambda-z", "half-life",
                                  "auc-inf-observed", "auc-inf-fitted", "mrt-inf-observed", "mrt-inf-fitted",
                                  "cl-observed", "cl-fitted", "vz-observed", "vz-fitted", "vss-observed", "vss-fitted"}
            Dim identityHeaders = Fields("Profile|Subject|Period|Treatment|Analyte|Sequence|Dose event|Status",
                                         "Profil|Subjekt|Perióda|Liečba|Analyt|Sekvencia|Dávková udalosť|Stav", sk)
            Dim summaryHeader As New List(Of String)(identityHeaders)
            summaryHeader.AddRange(Fields("Samples|Post-dose points|Positive observations|Reordered",
                                          "Vzorky|Body po dávke|Kladné pozorovania|Zoradené", sk))
            If result IsNot Nothing Then
                Dim route = validation.Prepared.First().Options.Route
                For Each id In summaryMetrics
                    summaryHeader.Add(MetricLabel(id, route))
                    summaryHeader.Add(id & If(sk, " – stav", " status"))
                Next
            End If

            For index = 0 To validation.Prepared.Count - 1
                Dim profile = validation.Prepared(index)
                Dim id = index + 1
                Dim run = If(result Is Nothing, Nothing, result.Results(index))
                Dim state = If(run IsNot Nothing, "computed", profile.Status)
                Dim row As New List(Of Object) From {
                    id, profile.Key.Item1, profile.Key.Item2, profile.Key.Item3, profile.Key.Item4,
                    profile.Sequence, profile.EventId, state, profile.Samples.Count,
                    If(profile.Points Is Nothing, 0, profile.Points.Count),
                    If(profile.Points Is Nothing, 0, profile.Points.Where(Function(point) point.Concentration > 0).Count()),
                    profile.Reordered
                }
                If result IsNot Nothing Then
                    Dim byId = run?.Metrics.ToDictionary(Function(metric) metric.Id)
                    For Each metricId In summaryMetrics
                        If byId IsNot Nothing AndAlso byId.ContainsKey(metricId) Then
                            row.Add(byId(metricId).Value)
                            row.Add(byId(metricId).Status)
                        Else
                            row.Add(Nothing)
                            row.Add(If(run Is Nothing, state, "unavailable"))
                        End If
                    Next
                End If
                summary.Add(row.ToArray())
                Dim opt = profile.Options
                If opt IsNot Nothing Then
                    regimen.Add({id, opt.Route.ToString(), DisplayValue(profile.OriginalDose), profile.DoseUnit, DisplayValue(opt.Dose),
                                 DisplayValue(profile.DoseTime), profile.TimeUnit, profile.ConcentrationUnit,
                                 profile.DoseFactor, profile.TimeFactor, profile.ConcentrationFactor,
                                 DisplayValue(profile.OriginalDuration), DisplayValue(profile.OriginalRate), DisplayValue(opt.InfusionDuration),
                                 If(Positive(opt.InfusionDuration) AndAlso Positive(opt.Dose / opt.InfusionDuration),
                                    DisplayValue(opt.Dose / opt.InfusionDuration.GetValueOrDefault()), Nothing),
                                 opt.Origin.ToString(), opt.SuppliedC0, opt.Integration.ToString(),
                                 opt.Cutoff, opt.PartialStart, opt.PartialEnd,
                                 If(opt.TerminalRows Is Nothing, "automatic", "manual"), profile.Lloq})
                End If

                For Each sample In profile.Samples
                    samples.Add({id, sample.Source.Row, sample.Source.Address, DisplayValue(sample.Source.Time),
                                 DisplayValue(sample.Source.Concentration), sample.RelativeTime,
                                 sample.NormalizedConcentration, sample.Status, sample.Error?.RawText,
                                 sample.Error?.NativeCode, sample.Terminal, DisplayValue(sample.Source.Dose),
                                 DisplayValue(sample.Source.DoseTime), DisplayValue(sample.Source.InfusionDuration),
                                 DisplayValue(sample.Source.InfusionRate), DisplayValue(sample.Source.DoseEvent),
                                 sample.ConcentrationStatus, sample.TerminalInputStatus})
                Next
                If run Is Nothing Then
                    If result IsNot Nothing Then
                        For Each metric In result.Results.First(Function(item) item IsNot Nothing).Metrics
                            metrics.Add({id, metric.Id, MetricLabel(metric.Id, opt.Route), Nothing, metric.Unit, state})
                        Next
                    End If
                    Continue For
                End If

                If run.OriginPoint IsNot Nothing AndAlso run.OriginPoint.Row = 0 Then
                    samples.Add({id, Nothing, Nothing, Nothing, Nothing,
                                 run.OriginPoint.Time, run.OriginPoint.Concentration, run.OriginStatus,
                                 Nothing, Nothing, False, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing, Nothing})
                End If
                For Each metric In run.Metrics
                    metrics.Add({id, metric.Id, MetricLabel(metric.Id, opt.Route), metric.Value, metric.Unit, metric.Status})
                Next
                For Each segment In run.Intervals
                    intervals.Add({id, segment.Purpose, RowValue(segment.SourceStartRow), RowValue(segment.SourceEndRow),
                                   segment.Start.Time, segment.End.Time, DisplayValue(segment.Start.Concentration),
                                   DisplayValue(segment.End.Concentration), segment.Method.ToString(), segment.Fallback,
                                   segment.Auc, segment.Aumc, segment.CumulativeAuc, segment.CumulativeAumc, segment.Status})
                Next
                Dim fit = run.Terminal
                If fit.Status = "unresolved-terminal-decline" Then
                    warnings.Add(New OutputDiagnosticArtifact("nca-terminal-unresolved-" & id.ToString(CultureInfo.InvariantCulture),
                        OutputDiagnosticSeverity.Warning, fit.Status,
                        String.Format(CultureInfo.InvariantCulture,
                            Choose(sk, "Profile {0}: The terminal decline cannot be distinguished from rounding error. Terminal estimates are unavailable.",
                                   "Profil {0}: Terminálny pokles sa nedá odlíšiť od chyby zaokrúhlenia. Terminálne odhady nie sú dostupné."), id)))
                End If
                Dim endPoint = run.InfusionEndPoint
                Dim endConcentration As Double? = Nothing
                If endPoint IsNot Nothing AndAlso Finite(endPoint.Concentration) Then endConcentration = endPoint.Concentration
                terminal.Add({id, run.OriginStatus, fit.Status, RowsText(fit.Rows), fit.CandidateCount, fit.Slope,
                              fit.Intercept, fit.RSquared, fit.AdjustedRSquared, fit.LambdaZ, fit.HalfLife,
                              fit.FittedLast, run.InfusionEnd, run.InfusionRate, run.InfusionEndStatus,
                              RowsText(run.OriginBasisRows), run.PeakRow, run.LastRow, endPoint?.Row, endConcentration})
                For Each candidate In fit.Candidates
                    candidates.Add({id, candidate.FirstRow, candidate.LastRow, candidate.PointCount,
                                    candidate.Status, candidate.Slope, candidate.AdjustedRSquared})
                Next
            Next

            artifacts.Add(Table("nca-summary", Choose(sk, "Profile summary", "Súhrn profilov"), summaryHeader.ToArray(), summary))
            artifacts.Add(Table("nca-source", Choose(sk, "Capture", "Výber údajov"),
                                Fields("Source|Header|Capture state|Eligible",
                                       "Zdroj|Hlavička|Stav výberu|Vhodné na analýzu", sk),
                                New List(Of Object()) From {New Object() {validation.Source, validation.HasHeader, validation.Status, validation.CanRun}}))
            artifacts.Add(Table("nca-regimen", Choose(sk, "Regimen, options and unit conversions", "Dávkovanie, nastavenia a prevody jednotiek"),
                                Fields("Profile|Route|Dose input|Dose unit|Dose (mg)|Dose time input|Time unit|Concentration unit|Dose multiplier|Time multiplier|Concentration multiplier|Duration input|Rate input|Duration (h)|Rate (mg/h)|Origin setting|Supplied C0 (mg/L)|Integration|Cutoff (h)|Partial start (h)|Partial end (h)|Terminal setting|LLOQ input",
                                       "Profil|Cesta podania|Zadaná dávka|Jednotka dávky|Dávka (mg)|Zadaný čas dávky|Jednotka času|Jednotka koncentrácie|Násobiteľ dávky|Násobiteľ času|Násobiteľ koncentrácie|Zadané trvanie|Zadaná rýchlosť|Trvanie (h)|Rýchlosť (mg/h)|Nastavenie počiatku|Zadaná C0 (mg/L)|Integrácia|Hranica (h)|Začiatok intervalu (h)|Koniec intervalu (h)|Výber terminálnej fázy|Zadaná LLOQ", sk), regimen))
            artifacts.Add(Table("nca-samples", Choose(sk, "Source sample audit", "Audit zdrojových vzoriek"),
                                Fields("Profile|Worksheet row|Address|Time input|Concentration input|Relative time (h)|Concentration (mg/L)|Status|Cell error|Native error|Manual terminal mark|Dose input|Dose time input|Duration input|Rate input|Dose event input|Concentration status|Terminal mark status",
                                       "Profil|Riadok hárka|Adresa|Zadaný čas|Zadaná koncentrácia|Relatívny čas (h)|Koncentrácia (mg/L)|Stav|Chyba bunky|Kód chyby|Manuálny výber|Zadaná dávka|Zadaný čas dávky|Zadané trvanie|Zadaná rýchlosť|Zadaná udalosť|Stav koncentrácie|Stav značky výberu", sk), samples))
            If result IsNot Nothing Then
                artifacts.Add(Table("nca-metrics", Choose(sk, "Endpoint availability and units", "Dostupnosť a jednotky ukazovateľov"),
                                    Fields("Profile|Endpoint|Label|Value|Unit|Status", "Profil|Ukazovateľ|Názov|Hodnota|Jednotka|Stav", sk), metrics))
                artifacts.Add(Table("nca-intervals", Choose(sk, "Interval contributions in hours and mg/L", "Príspevky intervalov v hodinách a mg/L"),
                                    Fields("Profile|Purpose|Left source row|Right source row|Start (h)|End (h)|Start (mg/L)|End (mg/L)|Method|Fallback|AUC|AUMC|Cumulative AUC|Cumulative AUMC|Status",
                                           "Profil|Účel|Ľavý riadok|Pravý riadok|Začiatok (h)|Koniec (h)|Začiatok (mg/L)|Koniec (mg/L)|Metóda|Náhradný postup|AUC|AUMC|Kumulatívna AUC|Kumulatívna AUMC|Stav", sk), intervals))
                artifacts.Add(Table("nca-terminal", Choose(sk, "Origin and terminal fit", "Počiatok a terminálny odhad"),
                                    Fields("Profile|Origin|Terminal status|Worksheet rows|Candidates|Slope|Intercept|R²|Adjusted R²|Lambda z (1/h)|Half-life (h)|Fitted last (mg/L)|Infusion end (h)|Infusion rate (mg/h)|End sample|Origin basis rows|Peak row|Last row|Infusion end row|Infusion end concentration (mg/L)",
                                           "Profil|Počiatok|Stav odhadu|Riadky hárka|Kandidáti|Smernica|Konštanta|R²|Upravené R²|Lambda z (1/h)|Polčas (h)|Odhad poslednej (mg/L)|Koniec infúzie (h)|Rýchlosť infúzie (mg/h)|Vzorka na konci|Riadky pre počiatok|Riadok maxima|Posledný riadok|Riadok konca infúzie|Koncentrácia na konci infúzie (mg/L)", sk), terminal))
                artifacts.Add(Table("nca-candidates", Choose(sk, "Terminal candidates", "Kandidáti terminálnej fázy"),
                                    Fields("Profile|First row|Last row|Count|Status|Slope|Adjusted R²",
                                           "Profil|Prvý riadok|Posledný riadok|Počet|Stav|Smernica|Upravené R²", sk), candidates))
            End If
            artifacts.AddRange(warnings)
            If validation.Status <> "available" Then
                Dim message = Choose(sk, "The capture is ineligible for analysis.", "Výber údajov nie je vhodný na analýzu.")
                If validation.GroupingRole.HasValue Then
                    Dim roles = Fields("Subject|Period|Treatment|Analyte", "Subjekt|Perióda|Liečba|Analyt", sk)
                    message = String.Format(CultureInfo.InvariantCulture,
                        Choose(sk, "Enter a valid {0} value at {1} to group the profiles.",
                               "Na zoskupenie profilov zadajte platnú hodnotu pre pole {0} na pozícii {1}."),
                        roles(CInt(validation.GroupingRole.Value)), validation.GroupingAddress)
                End If
                artifacts.Add(New OutputDiagnosticArtifact("nca-capture-fault", OutputDiagnosticSeverity.Fault,
                    validation.Status, message, validation.GroupingAddress))
            End If
            Return New OutputDocument(artifacts)
        End Function

        Private Shared Function MetricLabel(id As String, route As Global.BESHStatNG.Core.Nca.NcaRoute) As String
            If route = Global.BESHStatNG.Core.Nca.NcaRoute.EV Then
                If id.StartsWith("cl-", StringComparison.Ordinal) Then Return "CL/F " & id.Substring(3)
                If id.StartsWith("vz-", StringComparison.Ordinal) Then Return "Vz/F " & id.Substring(3)
            End If
            Return id
        End Function

        Private Shared Function RowValue(row As Integer) As Object
            Return If(row > 0, CType(row, Object), Nothing)
        End Function

        Private Shared Function RowsText(rows As IReadOnlyList(Of Integer)) As String
            If rows Is Nothing Then Return ""
            Return String.Join(", ", rows.Select(Function(row) row.ToString(CultureInfo.InvariantCulture)))
        End Function

        Private Shared Function DisplayValue(value As Object) As Object
            If value Is Nothing Then Return Nothing
            Dim native = TryCast(value, SpreadsheetExcelErrorValue)
            If native IsNot Nothing Then Return native.RawText
            Dim status = NumberStatus(value)
            If status = "nonfinite" Then Return Convert.ToString(value, CultureInfo.InvariantCulture)
            If status = "available" OrElse TypeOf value Is String OrElse TypeOf value Is Boolean Then Return value
            Return value.GetType().Name
        End Function

        Private Shared Function Table(id As String, title As String, headers As String(), rows As List(Of Object())) As OutputTableArtifact
            Dim values(rows.Count + 1, headers.Length - 1) As Object
            values(0, 0) = title
            For col = 0 To headers.Length - 1
                values(1, col) = headers(col)
            Next
            For row = 0 To rows.Count - 1
                For col = 0 To headers.Length - 1
                    values(row + 2, col) = rows(row)(col)
                Next
            Next
            Return New OutputTableArtifact(id, New ResultTableOutputModel(values, 1, 0, 0, titleRows:=1), title)
        End Function

        Private Shared Function Fields(english As String, slovak As String, sk As Boolean) As String()
            Return Choose(sk, english, slovak).Split("|"c)
        End Function

        Private Shared Function Choose(sk As Boolean, english As String, slovak As String) As String
            Return If(sk, slovak, english)
        End Function
    End Class
End Namespace
