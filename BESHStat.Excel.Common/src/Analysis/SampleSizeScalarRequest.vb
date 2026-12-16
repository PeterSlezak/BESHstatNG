Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.SampleSizeCalc

Public NotInheritable Class SampleSizeScalarValue
    Public Sub New(role As String, value As Object)
        Me.New(role, value, True, False)
    End Sub

    Friend Sub New(role As String, value As Object, isProvided As Boolean, Optional wasDefaulted As Boolean = False)
        Me.Role = role
        Me.Value = value
        Me.IsProvided = isProvided
        Me.WasDefaulted = wasDefaulted
    End Sub

    Public ReadOnly Property Role As String
    Public ReadOnly Property Value As Object
    Public ReadOnly Property IsProvided As Boolean
    Public ReadOnly Property WasDefaulted As Boolean

    Public Shared Function Omitted(role As String) As SampleSizeScalarValue
        Return New SampleSizeScalarValue(role, Nothing, False)
    End Function
End Class

Public NotInheritable Class SampleSizeScalarCompilation
    Friend Sub New(request As SampleSizeScalarRequest, issues As IEnumerable(Of SpreadsheetValidationIssue))
        Me.Request = request
        Validation = New SpreadsheetValidationReport(issues)
    End Sub

    Public ReadOnly Property Request As SampleSizeScalarRequest
    Public ReadOnly Property Validation As SpreadsheetValidationReport
    Public ReadOnly Property Success As Boolean
        Get
            Return Request IsNot Nothing AndAlso Not Validation.HasErrors
        End Get
    End Property
End Class

''' <summary>Validated immutable range-free scalar intent. Worksheet admission preferences do not apply.</summary>
Public NotInheritable Class SampleSizeScalarRequest
    Inherits SpreadsheetAnalysisInput

    Private Sub New(schema As SampleSizeScalarSchema, values As IEnumerable(Of SampleSizeScalarValue), alpha As Double,
                    alphaDefaulted As Boolean, beta As Double?, betaDefaulted As Boolean, effectiveDefaultAlpha As Double?)
        Me.Schema = schema
        Me.Values = Array.AsReadOnly(values.ToArray())
        Me.Alpha = alpha
        AlphaWasDefaulted = alphaDefaulted
        Me.Beta = beta
        BetaWasDefaulted = betaDefaulted
        Me.EffectiveDefaultAlpha = effectiveDefaultAlpha
    End Sub

    Public ReadOnly Property Schema As SampleSizeScalarSchema
    Public ReadOnly Property Values As IReadOnlyList(Of SampleSizeScalarValue)
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property AlphaWasDefaulted As Boolean
    Public ReadOnly Property EffectiveDefaultAlpha As Double?
    Public ReadOnly Property Beta As Double?
    Public ReadOnly Property BetaWasDefaulted As Boolean
    Public ReadOnly Property Method As SampleSizePlanningMethod
        Get
            Return Schema.Method
        End Get
    End Property
    Public ReadOnly Property TargetPower As Double?
        Get
            If Not Beta.HasValue Then Return Nothing
            Return 1.0R - Beta.Value
        End Get
    End Property

    Public Shared Function Compile(method As SampleSizePlanningMethod, supplied As IEnumerable(Of SampleSizeScalarValue),
                                   Optional effectiveDefaultAlpha As Double? = Nothing, Optional alpha As Double? = Nothing,
                                   Optional beta As Double? = Nothing) As SampleSizeScalarCompilation
        Dim issues As New List(Of SpreadsheetValidationIssue)
        If Not [Enum].IsDefined(GetType(SampleSizePlanningMethod), method) Then
            Return New SampleSizeScalarCompilation(Nothing, {Issue("planning.method", "Select a supported planning variant.", "method")})
        End If
        Dim schema = SampleSizeScalarSchemas.Describe(method)
        If effectiveDefaultAlpha.HasValue AndAlso Not OpenUnit(effectiveDefaultAlpha.Value) Then issues.Add(Issue("planning.alpha-default", "The effective default alpha must lie strictly between zero and one.", "alpha"))
        If Not alpha.HasValue AndAlso Not effectiveDefaultAlpha.HasValue Then issues.Add(Issue("planning.alpha-context", "Supply an explicit alpha or an effective default alpha context.", "alpha"))
        Dim effectiveAlpha = If(alpha, If(effectiveDefaultAlpha, Double.NaN))
        If Not OpenUnit(effectiveAlpha) Then issues.Add(Issue("planning.alpha", "Alpha must lie strictly between zero and one.", "alpha"))
        If schema.Description.Family = SampleSizeFamily.UnpairedT AndAlso schema.Description.AlphaIsOneSided AndAlso effectiveAlpha >= 0.5R Then
            issues.Add(Issue("planning.alpha-one-sided", "This one-sided t planning alpha must be below 0.5.", "alpha"))
        End If
        Dim effectiveBeta As Double? = Nothing
        If schema.Description.BetaVisible Then
            effectiveBeta = If(beta, 0.2R)
            If Not OpenUnit(effectiveBeta.Value) Then issues.Add(Issue("planning.beta", "Beta must lie strictly between zero and one.", "beta"))
        ElseIf beta.HasValue Then
            issues.Add(Issue("planning.beta-inactive", "Beta does not apply to LoA precision planning.", "beta"))
        End If
        Dim family = schema.Description.Family
        If issues.Count = 0 AndAlso (family = SampleSizeFamily.LogRank OrElse family = SampleSizeFamily.Cox) AndAlso
            Not SurvivalPlanningNumerics.SupportsDirectionalPower(effectiveAlpha, effectiveBeta.Value, True) Then
            issues.Add(Issue("planning.survival-power", "Target power must exceed half of alpha for this event-count approximation. Reduce beta.", "beta"))
        End If

        Dim known = schema.Fields.ToDictionary(Function(field) field.Role, StringComparer.Ordinal)
        Dim received As New Dictionary(Of String, SampleSizeScalarValue)(StringComparer.Ordinal)
        If supplied Is Nothing Then
            issues.Add(Issue("planning.inputs-required", "Planning scalar fields are required.", "inputs"))
        Else
            Dim suppliedCount = 0
            For Each item In supplied
                suppliedCount += 1
                If suppliedCount > schema.Fields.Count Then
                    issues.Add(Issue("planning.role-count", "Supply only the roles active for this variant.", "inputs"))
                    Exit For
                End If
                If item Is Nothing OrElse item.Role Is Nothing OrElse Not known.ContainsKey(item.Role) Then
                    issues.Add(Issue("planning.role", "A scalar role is unknown or inactive for this variant.", "inputs"))
                ElseIf received.ContainsKey(item.Role) Then
                    issues.Add(Issue("planning.role-duplicate", "Supply each scalar role exactly once.", "inputs." & item.Role))
                Else
                    received.Add(item.Role, item)
                End If
            Next
        End If

        Dim admitted As New List(Of SampleSizeScalarValue)
        For Each field In schema.Fields
            Dim item As SampleSizeScalarValue = Nothing
            If Not received.TryGetValue(field.Role, item) Then
                issues.Add(Issue("planning.role-missing", "A required role entry is missing. Omit optional values explicitly.", "inputs." & field.Role))
                Continue For
            End If
            If Not item.IsProvided Then
                If Not field.Optional Then
                    issues.Add(Issue("planning.required", "This scalar value is required.", "inputs." & field.Role))
                Else
                    admitted.Add(New SampleSizeScalarValue(field.Role, If(field.Role = "rSquaredWithOtherCovariates", CObj(0.0R), Nothing), False))
                End If
                Continue For
            End If
            Dim rightKind = If(field.Kind = SampleSizeScalarKind.ExactInteger, TypeOf item.Value Is Integer, TypeOf item.Value Is Double)
            If Not rightKind Then
                issues.Add(Issue("planning.type", "Supply the declared finite double or exact integer type.", "inputs." & field.Role))
                Continue For
            End If
            Dim number = If(field.Kind = SampleSizeScalarKind.ExactInteger, CDbl(DirectCast(item.Value, Integer)), DirectCast(item.Value, Double))
            If Not Finite(number) Then
                issues.Add(Issue("planning.nonfinite", "A supplied scalar must be finite.", "inputs." & field.Role))
                Continue For
            End If
            Dim valid As Boolean
            Select Case field.Domain
                Case SampleSizeScalarDomain.Nonzero : valid = number <> 0.0R
                Case SampleSizeScalarDomain.Positive : valid = number > 0.0R
                Case SampleSizeScalarDomain.OpenUnitInterval : valid = OpenUnit(number)
                Case SampleSizeScalarDomain.UnitIntervalExcludingOne : valid = number >= 0.0R AndAlso number < 1.0R
                Case SampleSizeScalarDomain.HazardRatio : valid = number > 0.0R AndAlso number <> 1.0R
                Case SampleSizeScalarDomain.RepeatedMeasurementCount : valid = number >= 2.0R
                Case Else : valid = True
            End Select
            If Not valid Then
                issues.Add(Issue("planning.domain", "The scalar is outside this role's planning domain.", "inputs." & field.Role))
            Else
                admitted.Add(New SampleSizeScalarValue(field.Role, item.Value, True, item.WasDefaulted))
            End If
        Next
        If issues.Count = 0 Then ValidateRelations(schema, admitted, issues)
        If issues.Count > 0 Then Return New SampleSizeScalarCompilation(Nothing, issues)
        Return New SampleSizeScalarCompilation(New SampleSizeScalarRequest(schema, admitted, effectiveAlpha,
            Not alpha.HasValue, effectiveBeta, schema.Description.BetaVisible AndAlso Not beta.HasValue, effectiveDefaultAlpha), issues)
    End Function

    Private Shared Sub ValidateRelations(schema As SampleSizeScalarSchema, values As IEnumerable(Of SampleSizeScalarValue), issues As List(Of SpreadsheetValidationIssue))
        Dim fields = values.ToDictionary(Function(value) value.Role, Function(value) value.Value, StringComparer.Ordinal)
        Dim family = schema.Description.Family
        Dim hypothesis = schema.Description.Hypothesis
        If family = SampleSizeFamily.SingleProportion AndAlso CDbl(fields("prop")) = CDbl(fields("H0Prop")) Then
            issues.Add(Issue("planning.effect-zero", "Anticipated and null proportions must differ.", "inputs.prop"))
        ElseIf family = SampleSizeFamily.Icc AndAlso CDbl(fields("nullIcc")) >= CDbl(fields("alternativeIcc")) Then
            issues.Add(Issue("planning.icc-order", "Alternative ICC must exceed null ICC.", "inputs.alternativeIcc"))

        ElseIf family = SampleSizeFamily.UnpairedT OrElse family = SampleSizeFamily.IndependentProportions Then
            Dim difference = If(family = SampleSizeFamily.UnpairedT,
                If(hypothesis = SampleSizeHypothesis.Superiority, CDbl(fields("diff")), CDbl(fields("expectedDifference"))),
                CDbl(fields("experimentalProp")) - CDbl(fields("controlProp")))
            If hypothesis = SampleSizeHypothesis.Superiority Then
                If difference = 0.0R Then issues.Add(Issue("planning.effect-zero", "Superiority requires a nonzero expected difference.", "inputs.experimentalProp"))
                Return
            End If
            Dim margin = CDbl(fields("marginAbsolute"))
            If difference <= -margin OrElse (hypothesis = SampleSizeHypothesis.Equivalence AndAlso difference >= margin) Then
                issues.Add(Issue("planning.margin", "The expected difference must lie on the favorable side of each selected margin.", "inputs.marginAbsolute"))
            End If
            If family = SampleSizeFamily.IndependentProportions AndAlso
               (Not OpenUnit(CDbl(fields("controlProp")) - margin) OrElse
                (hypothesis = SampleSizeHypothesis.Equivalence AndAlso Not OpenUnit(CDbl(fields("experimentalProp")) - margin))) Then
                issues.Add(Issue("planning.margin-null", "The selected component null proportions must lie strictly between zero and one.", "inputs.marginAbsolute"))
            End If
        End If
    End Sub

    Friend Function ToLegacy() As SampleSizePlanningRequest
        Dim numbers = Values.Select(Function(field)
            If field.Role = "overallEventProportion" AndAlso Not field.IsProvided Then Return Double.NaN
            If TypeOf field.Value Is Integer Then Return CDbl(DirectCast(field.Value, Integer))
            Return DirectCast(field.Value, Double)
        End Function).ToArray()
        Dim repeats = Values.FirstOrDefault(Function(field) field.Role = "observationsPerSubjectValue")
        Dim eventRole = Values.FirstOrDefault(Function(field) field.Role = "overallEventProportion")
        Dim rSquared = Values.FirstOrDefault(Function(field) field.Role = "rSquaredWithOtherCovariates")
        Return New SampleSizePlanningRequest(Method, Alpha, If(Beta, Double.NaN), numbers,
            If(repeats Is Nothing, 0, DirectCast(repeats.Value, Integer)),
            eventRole Is Nothing OrElse eventRole.IsProvided, rSquared Is Nothing OrElse rSquared.IsProvided)
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
    Private Shared Function OpenUnit(value As Double) As Boolean
        Return Finite(value) AndAlso value > 0.0R AndAlso value < 1.0R
    End Function
    Friend Shared Function Issue(code As String, message As String, field As String) As SpreadsheetValidationIssue
        Return New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, "planning." & field)
    End Function
End Class

''' <summary>Mode-owned editable intent; compilation takes the effective preference alpha explicitly.</summary>
Public NotInheritable Class SampleSizeScalarDraft
    Private valuesByRole As Dictionary(Of String, SampleSizeScalarValue)
    Private explicitAlpha As Double?
    Private explicitBeta As Double?
    Private schemaSnapshot As SampleSizeScalarSchema
    Private revisionValue As Long

    Public Sub New(method As SampleSizePlanningMethod)
        Reset(method)
    End Sub

    Public Event Changed As EventHandler
    Public ReadOnly Property Schema As SampleSizeScalarSchema
        Get
            Return schemaSnapshot
        End Get
    End Property
    Public ReadOnly Property Revision As Long
        Get
            Return revisionValue
        End Get
    End Property
    Public ReadOnly Property Values As IReadOnlyList(Of SampleSizeScalarValue)
        Get
            Return Array.AsReadOnly(Schema.Fields.Select(Function(field) valuesByRole(field.Role)).ToArray())
        End Get
    End Property

    Public Sub Reset(method As SampleSizePlanningMethod)
        Dim fresh = SampleSizeScalarSchemas.Describe(method)
        schemaSnapshot = fresh
        valuesByRole = fresh.Fields.ToDictionary(Function(field) field.Role,
            Function(field) New SampleSizeScalarValue(field.Role, field.DefaultValue, True, True), StringComparer.Ordinal)
        explicitAlpha = Nothing
        explicitBeta = Nothing
        NotifyChanged()
    End Sub

    Public Sub SetValue(role As String, value As Object)
        RequireRole(role)
        valuesByRole(role) = New SampleSizeScalarValue(role, value)
        NotifyChanged()
    End Sub

    Public Sub Omit(role As String)
        RequireRole(role)
        valuesByRole(role) = SampleSizeScalarValue.Omitted(role)
        NotifyChanged()
    End Sub

    Public Sub SetAlpha(value As Double?)
        explicitAlpha = value
        NotifyChanged()
    End Sub

    Public Sub SetBeta(value As Double?)
        explicitBeta = value
        NotifyChanged()
    End Sub

    Public Function Compile(effectiveDefaultAlpha As Double) As SampleSizeScalarCompilation
        Return SampleSizeScalarRequest.Compile(Schema.Method, Values, effectiveDefaultAlpha, explicitAlpha, explicitBeta)
    End Function

    Private Sub RequireRole(role As String)
        If role Is Nothing OrElse Not valuesByRole.ContainsKey(role) Then Throw New ArgumentException("The role does not belong to the selected planning variant.", NameOf(role))
    End Sub

    Private Sub NotifyChanged()
        revisionValue += 1
        RaiseEvent Changed(Me, EventArgs.Empty)
    End Sub
End Class
