Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq

Public Enum SampleSizeScalarKind
    FiniteDouble
    ExactInteger
End Enum

Public Enum SampleSizeScalarDomain
    Finite
    Nonzero
    Positive
    OpenUnitInterval
    UnitIntervalExcludingOne
    HazardRatio
    RepeatedMeasurementCount
End Enum

Public NotInheritable Class SampleSizeScalarField
    Friend Sub New(role As String, value As Object, kind As SampleSizeScalarKind, domain As SampleSizeScalarDomain,
                   units As String, optionalValue As Boolean)
        Me.Role = role
        DefaultValue = value
        Me.Kind = kind
        Me.Domain = domain
        Me.Units = units
        [Optional] = optionalValue
    End Sub

    Public ReadOnly Property Role As String
    Public ReadOnly Property DefaultValue As Object
    Public ReadOnly Property Kind As SampleSizeScalarKind
    Public ReadOnly Property Domain As SampleSizeScalarDomain
    Public ReadOnly Property Units As String
    Public ReadOnly Property Label As String
        Get
            Select Case Role
                Case "diff", "expectedDifference" : Return "Planned difference"
                Case "sd", "sdSuperiority" : Return "Standard deviation"
                Case "prop" : Return "Planned proportion"
                Case "H0Prop" : Return "Null proportion"
                Case "controlProp" : Return "Planned control proportion"
                Case "experimentalProp" : Return "Planned experimental proportion"
                Case "kappa", "kappaSuperiority" : Return "Control / experimental allocation ratio"
                Case "marginAbsolute" : Return "Absolute margin"
                Case "hazardRatio" : Return "Hazard ratio (experimental / control)"
                Case "hazardRatioPerUnit" : Return "Hazard ratio per unit"
                Case "controlEventProportion" : Return "Planned control event proportion"
                Case "experimentalEventProportion" : Return "Planned experimental event proportion"
                Case "overallEventProportion" : Return "Overall event proportion"
                Case "covariateSd" : Return "Covariate standard deviation"
                Case "rSquaredWithOtherCovariates" : Return "R squared with other covariates"
                Case "nullIcc" : Return "Null ICC"
                Case "alternativeIcc" : Return "Alternative ICC"
                Case "observationsPerSubjectValue" : Return "Measurements per subject"
                Case "sdDifference" : Return "Standard deviation of paired differences"
                Case "desiredHalfWidth" : Return "Desired confidence interval half-width"
                Case "loaMultiplier" : Return "Limits of agreement SD multiplier"
                Case Else : Return Role
            End Select
        End Get
    End Property
    Public ReadOnly Property [Optional] As Boolean
    Public ReadOnly Property Required As Boolean
        Get
            Return Not [Optional]
        End Get
    End Property
    Public ReadOnly Property DefaultIsProvided As Boolean = True
End Class

''' <summary>Scalar roles reuse the established planning order and defaults.</summary>
Public NotInheritable Class SampleSizeScalarSchema
    Friend Sub New(method As SampleSizePlanningMethod)
        Me.Method = method
        Description = SampleSizePlanningDescriptions.Describe(method)
        Dim defaults = SampleSizePlanningDefaults.Inputs(method)
        Fields = Array.AsReadOnly(Description.FieldRoles.Select(Function(role, index)
            Dim kind = If(role = "observationsPerSubjectValue", SampleSizeScalarKind.ExactInteger, SampleSizeScalarKind.FiniteDouble)
            Dim value As Object = defaults(index)
            If kind = SampleSizeScalarKind.ExactInteger Then value = CInt(defaults(index))
            Dim units = If(role = "marginAbsolute" AndAlso Description.Family = SampleSizeFamily.IndependentProportions,
                           "Fraction", UnitsFor(role))
            Return New SampleSizeScalarField(role, value, kind, DomainFor(role), units,
                role = "rSquaredWithOtherCovariates" OrElse role = "overallEventProportion")
        End Function).ToArray())
    End Sub

    Public ReadOnly Property Method As SampleSizePlanningMethod
    Public ReadOnly Property VariantKey As String
        Get
            Return Description.MethodName
        End Get
    End Property
    ''' <summary>Ordered, typed result identities resolved before numerical execution.</summary>
    Public ReadOnly Property ResultFields As IReadOnlyList(Of SampleSizeResultFieldDescriptor)
        Get
            Return SampleSizeResultFields.Describe(Method)
        End Get
    End Property
    Public ReadOnly Property Description As SampleSizeMethodDescription
    Public ReadOnly Property Fields As IReadOnlyList(Of SampleSizeScalarField)
    Public ReadOnly Property NoWorksheetInput As Boolean = True
    Public ReadOnly Property OutputKind As String = "Passive tables"
    Public ReadOnly Property AllocationDirection As String
        Get
            Return If(Fields.Any(Function(field) field.Role = "kappa" OrElse field.Role = "kappaSuperiority"), "Control / experimental", Nothing)
        End Get
    End Property
    Public ReadOnly Property MarginDirection As String
        Get
            Return If(Fields.Any(Function(field) field.Role = "marginAbsolute"), "Experimental minus control", Nothing)
        End Get
    End Property
    Public ReadOnly Property AlphaConvention As String
        Get
            If Description.Family = SampleSizeFamily.BlandAltman Then Return "Two-sided LoA precision confidence interval"
            Return If(Description.AlphaIsOneSided, "One-sided", "Two-sided")
        End Get
    End Property
    Public ReadOnly Property Objective As String
        Get
            Select Case Description.Family
                Case SampleSizeFamily.PairedT : Return "Required pairs"
                Case SampleSizeFamily.UnpairedT, SampleSizeFamily.IndependentProportions : Return "Required control and experimental subjects"
                Case SampleSizeFamily.LogRank : Return "Required events and allocated subjects"
                Case SampleSizeFamily.Cox : Return "Required events and optional enrollment"
                Case SampleSizeFamily.Icc : Return "Required subjects and achieved one-way ICC power"
                Case SampleSizeFamily.BlandAltman : Return "Required pairs for LoA confidence interval half-width"
                Case Else : Return "Required subjects"
            End Select
        End Get
    End Property
    Public ReadOnly Property RoundingConvention As String
        Get
            Select Case Description.Family
                Case SampleSizeFamily.PairedT
                    Return "First estimable complete-pair count satisfying the strict Student t criterion; at least two pairs."
                Case SampleSizeFamily.UnpairedT
                    Return "First estimable experimental count satisfying the strict Student t criterion; controls use floor(experimental * kappa). TOST retains per-arm component maxima."
                Case SampleSizeFamily.IndependentProportions
                    If Description.Hypothesis = SampleSizeHypothesis.Superiority Then Return "Experimental counts use ceiling; control counts use floor(experimental * kappa), separately for corrected and uncorrected approximations."
                    Return "Margin-based experimental and control counts use ceiling. Upper TOST swaps groups and reciprocates allocation before mapping back; final counts are component maxima."
                Case SampleSizeFamily.LogRank
                    Return "Events, initial enrollment and each arm use the existing ceiling rules; total subjects is the actual integer arm sum."
                Case SampleSizeFamily.Cox
                    Return "Required events use ceiling; optional enrollment uses ceiling(events / event proportion)."
                Case SampleSizeFamily.Icc
                    Return "Existing one-way F-test integer minimum search, with actual achieved power."
                Case SampleSizeFamily.BlandAltman
                    Return "Existing integer minimum search for LoA confidence interval half-width."
                Case Else
                    Return "Anticipated-proportion normal approximation with existing upward integer rounding."
            End Select
        End Get
    End Property

    Private Shared Function DomainFor(role As String) As SampleSizeScalarDomain
        Select Case role
            Case "observationsPerSubjectValue" : Return SampleSizeScalarDomain.RepeatedMeasurementCount
            Case "diff" : Return SampleSizeScalarDomain.Nonzero
            Case "expectedDifference" : Return SampleSizeScalarDomain.Finite
            Case "hazardRatio", "hazardRatioPerUnit" : Return SampleSizeScalarDomain.HazardRatio
            Case "prop", "H0Prop", "controlProp", "experimentalProp", "controlEventProportion", "experimentalEventProportion", "overallEventProportion"
                Return SampleSizeScalarDomain.OpenUnitInterval
            Case "nullIcc", "alternativeIcc", "rSquaredWithOtherCovariates" : Return SampleSizeScalarDomain.UnitIntervalExcludingOne
            Case Else : Return SampleSizeScalarDomain.Positive
        End Select
    End Function

    Private Shared Function UnitsFor(role As String) As String
        Select Case role
            Case "observationsPerSubjectValue" : Return "Measurements per subject"
            Case "kappa", "kappaSuperiority" : Return "Control / experimental allocation ratio"
            Case "hazardRatio", "hazardRatioPerUnit" : Return "Hazard ratio"
            Case "prop", "H0Prop", "controlProp", "experimentalProp", "controlEventProportion", "experimentalEventProportion", "overallEventProportion", "rSquaredWithOtherCovariates"
                Return "Fraction"
            Case "nullIcc", "alternativeIcc" : Return "Intraclass correlation"
            Case "loaMultiplier" : Return "LoA SD multiplier"
            Case Else : Return "Measurement scale"
        End Select
    End Function
End Class

Public NotInheritable Class SampleSizeScalarSchemas
    Private Sub New()
    End Sub

    Public Shared Function Describe(method As SampleSizePlanningMethod) As SampleSizeScalarSchema
        Return New SampleSizeScalarSchema(method)
    End Function
End Class
