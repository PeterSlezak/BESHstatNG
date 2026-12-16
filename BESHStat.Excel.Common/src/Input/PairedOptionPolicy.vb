Option Explicit On
Option Strict On
Imports BESHStatNG.Core.Agreement
Imports System
Imports System.Collections.Generic


    Public Enum PairedDifferenceDirection
        FirstMinusSecond = 0
        SecondMinusFirst = 1
    End Enum
    Public Enum PairedAlternative
        TwoSided = 0
        Less = 1
        Greater = 2
    End Enum

    ''' <summary>Numeric request validation; host cultures and control state are captured by the caller.</summary>
    Public NotInheritable Class PairedOptionPolicy
        Private Shared ReadOnly NativeBlandScaleLabels As String() = {"Raw difference", "% of paired mean", "% of reference", "% of test", "Log ratio"}

        Private Sub New()
        End Sub

        Friend Shared Function CopyBlandScaleLabels() As String()
            Return DirectCast(NativeBlandScaleLabels.Clone(), String())
        End Function

        Friend Shared Function BlandScaleLabel(scale As BlandAltmanScale) As String
            Dim index = CInt(scale)
            If index < 0 OrElse index >= NativeBlandScaleLabels.Length Then Throw New ArgumentOutOfRangeException(NameOf(scale))
            Return NativeBlandScaleLabels(index)
        End Function

        Public Shared Function Validate(alpha As Double, alternative As PairedAlternative, direction As PairedDifferenceDirection) As SpreadsheetValidationReport
            Dim issues As New List(Of SpreadsheetValidationIssue)
            If Not Finite(alpha) OrElse alpha <= 0 OrElse alpha >= 1 Then Add(issues, "paired.alpha", "Alpha must be finite and strictly between zero and one.", "options.alpha")
            If Not [Enum].IsDefined(GetType(PairedAlternative), alternative) Then Add(issues, "paired.alternative", "Unknown alternative.", "options.alternative")
            If Not [Enum].IsDefined(GetType(PairedDifferenceDirection), direction) Then Add(issues, "paired.direction", "Unknown difference direction.", "options.direction")
            Return New SpreadsheetValidationReport(issues)
        End Function

        Public Shared Function ValidateLimits(enabled As Boolean, lower As Double, upper As Double) As SpreadsheetValidationReport
            Dim issues As New List(Of SpreadsheetValidationIssue)
            If enabled Then
                If Not Finite(lower) OrElse Not Finite(upper) Then
                    Add(issues, "bland.limits.finite", "Acceptable limits must be finite.", "options.limits")
                ElseIf lower > upper Then
                    Add(issues, "bland.limits.order", "The lower acceptable limit must not exceed the upper acceptable limit.", "options.limits")
                End If
            End If
            Return New SpreadsheetValidationReport(issues)
        End Function

        ''' <summary>Exact legacy UI fallback/precedence, with no fitting or unit conversion.</summary>
        Public Shared Function ProjectBland(modeIndex As Integer, scaleIndex As Integer, bootstrap As Boolean, bca As Boolean, jackknife As Boolean) As Global.BESHStatNG.Core.Agreement.BlandAltmanOptions
            Return New Global.BESHStatNG.Core.Agreement.BlandAltmanOptions With {
                .Mode = If(modeIndex = 1, Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.SimplePairs, If(modeIndex = 2, Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.RepeatedBySubject, Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.Auto)),
                .Scale = If(scaleIndex >= 0 AndAlso scaleIndex <= 4, CType(scaleIndex, Global.BESHStatNG.Core.Agreement.BlandAltmanScale), Global.BESHStatNG.Core.Agreement.BlandAltmanScale.RawDifference),
                .CiMethod = If(bootstrap, Global.BESHStatNG.Core.Agreement.AgreementCiMethod.BootstrapPercentile, If(bca, Global.BESHStatNG.Core.Agreement.AgreementCiMethod.BootstrapBCa, If(jackknife, Global.BESHStatNG.Core.Agreement.AgreementCiMethod.Jackknife, Global.BESHStatNG.Core.Agreement.AgreementCiMethod.Analytical)))
            }
        End Function

        Public Shared Function ValidateBland(options As Global.BESHStatNG.Core.Agreement.BlandAltmanOptions, x As IReadOnlyList(Of Double), y As IReadOnlyList(Of Double)) As SpreadsheetValidationReport
            Dim issues As New List(Of SpreadsheetValidationIssue)
            If options Is Nothing OrElse x Is Nothing OrElse y Is Nothing OrElse x.Count = 0 OrElse x.Count <> y.Count Then
                Add(issues, "bland.shape", "Matching nonempty paired values and options are required.", "input")
                Return New SpreadsheetValidationReport(issues)
            End If
            issues.AddRange(Validate(options.Alpha, PairedAlternative.TwoSided, PairedDifferenceDirection.SecondMinusFirst).Issues)
            If Not [Enum].IsDefined(GetType(Global.BESHStatNG.Core.Agreement.BlandAltmanScale), options.Scale) Then Add(issues, "bland.scale", "Unknown scale.", "options.scale")
            If Not [Enum].IsDefined(GetType(Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode), options.Mode) Then Add(issues, "bland.mode", "Unknown mode.", "options.mode")
            If Not [Enum].IsDefined(GetType(Global.BESHStatNG.Core.Agreement.AgreementCiMethod), options.CiMethod) Then Add(issues, "bland.ci", "Unknown interval method.", "options.ci")
            If options.SubjectIds IsNot Nothing AndAlso options.SubjectIds.Length <> x.Count Then Add(issues, "bland.subjects", "Subject IDs must match the paired observations.", "options.subjectIds")
            If options.Mode = Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.RepeatedBySubject AndAlso options.SubjectIds Is Nothing Then
                Add(issues, "bland.subjects.required", "Explicit Repeated mode requires a usable subject ID range. Supply IDs or choose Automatic or Simple.", "options.subjectIds")
            End If
            Dim usableSubjects = 0
            Dim requiresSubject = options.Mode <> Global.BESHStatNG.Core.Agreement.RepeatedBlandAltmanMode.SimplePairs AndAlso
                options.SubjectIds IsNot Nothing AndAlso options.SubjectIds.Length = x.Count
            For i = 0 To x.Count - 1
                If requiresSubject Then
                    Dim subject = options.SubjectIds(i)
                    If subject Is Nothing OrElse Convert.IsDBNull(subject) OrElse
                        (TypeOf subject Is String AndAlso String.IsNullOrWhiteSpace(DirectCast(subject, String))) Then
                        issues.Add(New SpreadsheetValidationIssue("bland.subject.filtered", SpreadsheetValidationSeverity.Warning, "Missing-subject whole pair is filtered by the engine before scale transformation.", "input.pairs", i + 1))
                        Continue For
                    End If
                End If
                ' The authoritative engine filters nonfinite whole pairs before transforming.
                If Not Finite(x(i)) OrElse Not Finite(y(i)) Then
                    issues.Add(New SpreadsheetValidationIssue("bland.pair.filtered", SpreadsheetValidationSeverity.Warning, "Nonfinite whole pair is filtered by the engine.", "input.pairs", i + 1))
                    Continue For
                End If
                If requiresSubject Then usableSubjects += 1
                Dim difference As Double, axis As Double, detail As String = Nothing
                If [Enum].IsDefined(GetType(Global.BESHStatNG.Core.Agreement.BlandAltmanXAxisMode), options.XAxisMode) AndAlso
                    Not Global.BESHStatNG.Core.Agreement.BlandAltmanAgreement.TryTransformPair(x(i), y(i), options, difference, axis, detail) Then
                    Dim code = If(detail.Contains("supported numeric range"), "bland.scale.nonfinite", "bland.scale.domain")
                    issues.Add(New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, detail, "input.pairs", i + 1))
                End If
            Next
            If requiresSubject AndAlso usableSubjects = 0 Then
                Add(issues, "bland.subjects.unusable", "The selected subject range has no usable IDs on complete pairs. Supply aligned IDs or choose Simple.", "options.subjectIds")
            End If
            Return New SpreadsheetValidationReport(issues)
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
        Private Shared Sub Add(issues As List(Of SpreadsheetValidationIssue), code As String, message As String, field As String)
            issues.Add(New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, field))
        End Sub
    End Class
