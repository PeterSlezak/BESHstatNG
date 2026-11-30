Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.regression


    ''' <summary>Opt-in public report. Owns a fresh request and fits it
    ''' once; no existing handle, cache or default inference is consumed.</summary>
    Public NotInheritable Class CompoundSymmetryInputReport
        Private Sub New()
        End Sub

        Public Shared Function Build(response As Double(), design As Double(,), subjects As Integer(),
                                     visits As Double(), sourceRows As Integer(), columnNames As String(),
                                     alpha As Double, Optional cancellationRequested As Func(Of Boolean) = Nothing,
                                     Optional interruptionRequested As Func(Of Boolean) = Nothing) As CompoundSymmetryReportOutcome
            If response Is Nothing OrElse design Is Nothing OrElse subjects Is Nothing OrElse
               visits Is Nothing OrElse sourceRows Is Nothing OrElse columnNames Is Nothing Then
                Return Unavailable("Explicit response, design, subject, visit, source-row and column-name inputs are required.")
            End If
            If response.Length < 7 OrElse response.Length > 128 OrElse design.GetLength(0) <> response.Length OrElse
               design.GetLength(1) <> 6 OrElse subjects.Length <> response.Length OrElse visits.Length <> response.Length OrElse
               sourceRows.Length <> response.Length OrElse columnNames.Length <> 6 OrElse
               Double.IsNaN(alpha) OrElse Double.IsInfinity(alpha) OrElse alpha <= 0.0R OrElse alpha >= 1.0R Then
                Return Unavailable("Only 7 to 128 observations, six fixed columns and finite 0 < alpha < 1 are supported.")
            End If
            ' Snapshot every caller-owned array before constructing or fitting a request.
            Dim y = DirectCast(response.Clone(), Double())
            Dim x = DirectCast(design.Clone(), Double(,))
            Dim sid = DirectCast(subjects.Clone(), Integer())
            Dim time = DirectCast(visits.Clone(), Double())
            Dim rows = DirectCast(sourceRows.Clone(), Integer())
            Dim names = DirectCast(columnNames.Clone(), String())
            If names.Any(Function(n) String.IsNullOrWhiteSpace(n)) OrElse names.Distinct(StringComparer.Ordinal).Count() <> 6 Then
                Return Unavailable("Six distinct nonblank fixed-column names are required.")
            End If
            If sid.Distinct().Count() < 2 OrElse sid.Distinct().Count() > 64 OrElse rows.Distinct().Count() <> rows.Length Then
                Return Unavailable("Two to 64 subjects and distinct source-row identities are required.")
            End If
            For Each a As Array In New Array() {y, x, time}
                For Each value As Double In a
                    If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Return Unavailable("All supplied numeric values must be finite; remove missing rows explicitly before this report.")
                Next
            Next
            Dim scheduled = time.Distinct().OrderBy(Function(v) v).ToArray()
            If scheduled.Length <> 3 Then Return Unavailable("Exactly three scheduled visit values are required.")
            Dim treatmentBySubject As New Dictionary(Of Integer, Double)()
            Dim seen As New Dictionary(Of Integer, HashSet(Of Double))()
            For i As Integer = 0 To y.Length - 1
                If treatmentBySubject.ContainsKey(sid(i)) Then
                    If treatmentBySubject(sid(i)) <> x(i, 1) Then Return Unavailable("Treatment must be constant within each subject in the supported two-arm repeated design.")
                Else
                    treatmentBySubject.Add(sid(i), x(i, 1))
                End If
                If Not seen.ContainsKey(sid(i)) Then seen.Add(sid(i), New HashSet(Of Double)())
                If Not seen(sid(i)).Add(time(i)) Then Return Unavailable("Each subject may contribute at most one row per scheduled visit.")
                Dim v2 = If(time(i) = scheduled(1), 1.0R, 0.0R)
                Dim v3 = If(time(i) = scheduled(2), 1.0R, 0.0R)
                If x(i, 0) <> 1.0R OrElse (x(i, 1) <> 0.0R AndAlso x(i, 1) <> 1.0R) OrElse
                   x(i, 2) <> v2 OrElse x(i, 3) <> v3 OrElse x(i, 4) <> x(i, 1) * v2 OrElse x(i, 5) <> x(i, 1) * v3 Then
                    Return Unavailable("Fixed columns must be intercept, binary treatment, visit-2, visit-3, treatment-by-visit-2 and treatment-by-visit-3.")
                End If
            Next
            Try
                Dim subjectLabels = Array.ConvertAll(sid, Function(id) CType(id, Object))
                Dim data = MixedModelWorkflowData.FromArrays(MixedModelWorkflowKind.MMRM, y, x, subjectLabels, time, rows)
                If data.CoreData Is Nothing OrElse data.Diagnostics.Any(Function(d) d.Blocking) Then Return Unavailable("The portable model input contract rejected this request.")
                Dim control As MixedModelControl = Nothing
                Dim request = UdfExtendedModelPreparation.CreateMmrmFitRequest(data.CoreData, New CompoundSymmetryR(),
                    MixedModelFitMethod.REML, names, MixedModelFixedInferenceMethod.KenwardRoger, time, False,
                    UdfScalarUtilitiesOptions.ParseMixedModelCovarianceOptimizerModeStrict("", "MMRM"),
                    MixedModelCovarianceGradientMode.Auto, control)
                UdfExtendedModelPreparation.ApplyMmrmInference(request, MixedModelFixedInferenceMethod.KenwardRoger)
                control = request.Control : control.MaxIter = 200 : request.Control = control
                request.CancellationRequested = cancellationRequested
                request.InterruptionRequested = interruptionRequested
                Dim fit As MixedModelResult = Nothing, policies As List(Of CsWholeInferencePolicy) = Nothing, diagnostic As String = Nothing
                If Not CsWholeInferenceProducer.TryFit(request, y, x, sid, rows, fit, policies, diagnostic) Then Return Unavailable(diagnostic)
                Dim policy = policies.Single(Function(p) p.Name = "EXPECTED_AFFINE_CANDIDATE")
                Dim labels As New List(Of String)(names)
                labels.AddRange({"Visit 1: treatment 1 - 0", "Visit 2: treatment 1 - 0", "Visit 3: treatment 1 - 0"})
                Dim contrasts As New List(Of Double())()
                For i As Integer = 0 To 8
                    Dim l(5) As Double
                    If i < 6 Then
                        l(i) = 1.0R
                    Else
                        l(1) = 1.0R
                        If i > 6 Then l(i - 3) = 1.0R
                    End If
                    contrasts.Add(l)
                Next
                Dim table = CompoundSymmetryInferenceReport.Build(policy, labels.ToArray(), contrasts, alpha, "Residual-CS REML: expected-affine Kenward-Roger inference")
                If table Is Nothing Then Return Unavailable("The requested approximate inference is unavailable.")
                table.AddFootnote("Opt-in residual-CS REML; expected natural-affine information, approximate Kenward-Roger covariance and denominator DF. V=(v-c)I+cJ. No exact t-law or nominal coverage guarantee.")
                table.AddFootnote("One fresh fit; no random effects; three scheduled visits and six fixed columns. Missing rows must be removed explicitly with retained source-row identities.")
                Return New CompoundSymmetryReportOutcome(True, table, "Available", fit, policies, rows)
            Catch ex As OperationCanceledException
                Return Unavailable("The fit was interrupted; no inference table is available.")
            Catch ex As ArgumentException
                Return Unavailable(ex.Message)
            Catch ex As ArithmeticException
                Return Unavailable(ex.Message)
            End Try
        End Function

        Private Shared Function Unavailable(reason As String) As CompoundSymmetryReportOutcome
            Dim table As New ResultTable()
            table.SetBody(New Object(,) {{"Availability", "Unavailable"}, {"Reason", reason}, {"Policy", "Opt-in bounded residual-CS report; no default inference substitution or partial result."}})
            table.AddHeaderTopRow({"CS inference status", "Value"})
            Return New CompoundSymmetryReportOutcome(False, table, reason, Nothing, Nothing, Nothing)
        End Function
    End Class

    Public NotInheritable Class CompoundSymmetryReportOutcome
        Friend Sub New(available As Boolean, report As ResultTable, diagnostic As String, fit As MixedModelResult,
                       policies As List(Of CsWholeInferencePolicy), sourceRows As Integer())
            Me.Available = available : Me.Report = report : Me.Diagnostic = diagnostic
            EvidenceFit = fit : EvidencePolicies = policies
            _sourceRows = If(sourceRows Is Nothing, Array.Empty(Of Integer)(), DirectCast(sourceRows.Clone(), Integer()))
        End Sub
        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Report As ResultTable
        Public ReadOnly Property Diagnostic As String
        Private ReadOnly _sourceRows As Integer()
        Public ReadOnly Property SourceRows As Integer()
            Get
                Return DirectCast(_sourceRows.Clone(), Integer())
            End Get
        End Property
        ' Isolated reference probes inspect these friend fields on the same actual fit;
        ' public callers receive only their own report and copied source identities.
        Friend ReadOnly EvidenceFit As MixedModelResult
        Friend ReadOnly EvidencePolicies As List(Of CsWholeInferencePolicy)
    End Class
