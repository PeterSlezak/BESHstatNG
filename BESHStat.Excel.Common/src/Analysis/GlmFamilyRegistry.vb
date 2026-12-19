Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.Linq
Imports System.Resources
Imports BESHStatNG.Core.regression

Public Enum GlmResponseRole
    FamilyResponse
    BinaryEvent
    Proportion
    GroupedTrials
End Enum

Public Enum GlmScaleMode
    Unit
    EstimatedPearson
    Mixture
End Enum

''' <summary>A contract descriptor carries no fitting or Office dispatch delegate.</summary>
Public NotInheritable Class GlmFamilySpecification
    Friend Sub New(id As String, kind As RegressionAnalysisKind, family As RegressionFamily?,
                   defaultLink As RegressionLink?, scale As GlmScaleMode)
        Me.Id = id
        Me.Kind = kind
        Me.Family = family
        Me.DefaultLink = defaultLink
        Me.Scale = scale
        If family.HasValue Then
            Dim coreFamily = FamilyUtils.createFamily(family.Value.ToString().ToLowerInvariant())
            Dim links = [Enum].GetValues(GetType(RegressionLink)).Cast(Of RegressionLink)().
                Where(Function(link) coreFamily.testLink(link.ToString())).ToArray()
            SupportedLinks = Array.AsReadOnly(links)
            If Not defaultLink.HasValue OrElse Not links.Contains(defaultLink.Value) Then
                Throw New InvalidOperationException("The GLM default link must be supported by Core.")
            End If
        Else
            SupportedLinks = Array.AsReadOnly(Array.Empty(Of RegressionLink)())
        End If
    End Sub

    Public ReadOnly Property Id As String
    Public ReadOnly Property Kind As RegressionAnalysisKind
    Public ReadOnly Property Family As RegressionFamily?
    Public ReadOnly Property DefaultLink As RegressionLink?
    Public ReadOnly Property SupportedLinks As IReadOnlyList(Of RegressionLink)
    Public ReadOnly Property Scale As GlmScaleMode
End Class

''' <summary>Normalized request for a downstream handler, or the first blocking diagnostic.</summary>
Public NotInheritable Class GlmFamilyBinding
    Friend Sub New(specification As GlmFamilySpecification, request As RegressionRequest,
                   responseRole As GlmResponseRole, fault As RegressionDiagnostic)
        Me.Specification = specification
        Me.Request = request
        Me.ResponseRole = responseRole
        Me.Fault = fault
    End Sub

    Public ReadOnly Property Specification As GlmFamilySpecification
    Public ReadOnly Property Request As RegressionRequest
    Public ReadOnly Property ResponseRole As GlmResponseRole
    Public ReadOnly Property Fault As RegressionDiagnostic
End Class

Public NotInheritable Class GlmFamilyRegistry
    Public Const PoissonId As String = "glm.poisson"
    Public Const GaussianId As String = "glm.gaussian"
    Public Const BinomialId As String = "glm.binomial"
    Public Const GammaId As String = "glm.gamma"
    Public Const FixedNegativeBinomialId As String = "glm.negative-binomial"
    Public Const NegativeBinomial2Id As String = "glm.nb2"
    Public Const ZeroInflatedPoissonId As String = "glm.zip"

    Private Shared ReadOnly faultMessages As New ResourceManager("BESHStatNG.Excel.Common.GlmContractFaults", GetType(GlmFamilyRegistry).Assembly)

    Private Shared ReadOnly specifications As IReadOnlyDictionary(Of String, GlmFamilySpecification) = Index({
        New GlmFamilySpecification(PoissonId, RegressionAnalysisKind.GeneralizedLinearModel, RegressionFamily.Poisson, RegressionLink.Log, GlmScaleMode.Unit),
        New GlmFamilySpecification(GaussianId, RegressionAnalysisKind.GeneralizedLinearModel, RegressionFamily.Gaussian, RegressionLink.Identity, GlmScaleMode.EstimatedPearson),
        New GlmFamilySpecification(BinomialId, RegressionAnalysisKind.GeneralizedLinearModel, RegressionFamily.Binomial, RegressionLink.Logit, GlmScaleMode.Unit),
        New GlmFamilySpecification(GammaId, RegressionAnalysisKind.GeneralizedLinearModel, RegressionFamily.Gamma, RegressionLink.Inverse, GlmScaleMode.EstimatedPearson),
        New GlmFamilySpecification(FixedNegativeBinomialId, RegressionAnalysisKind.GeneralizedLinearModel, RegressionFamily.NegativeBinomial, RegressionLink.Log, GlmScaleMode.Unit),
        New GlmFamilySpecification(NegativeBinomial2Id, RegressionAnalysisKind.NegativeBinomial2, RegressionFamily.NegativeBinomial, RegressionLink.Log, GlmScaleMode.Unit),
        New GlmFamilySpecification(ZeroInflatedPoissonId, RegressionAnalysisKind.ZeroInflatedPoisson, Nothing, Nothing, GlmScaleMode.Mixture)})

    Private Sub New()
    End Sub

    Friend Shared Function Index(entries As IEnumerable(Of GlmFamilySpecification)) As IReadOnlyDictionary(Of String, GlmFamilySpecification)
        Dim byId As New Dictionary(Of String, GlmFamilySpecification)(StringComparer.Ordinal)
        Dim models As New HashSet(Of Tuple(Of RegressionAnalysisKind, RegressionFamily?))
        For Each entry In entries
            If byId.ContainsKey(entry.Id) OrElse Not models.Add(Tuple.Create(entry.Kind, entry.Family)) Then
                Throw New ArgumentException("Duplicate GLM family contract.", NameOf(entries))
            End If
            byId.Add(entry.Id, entry)
        Next
        Return New ReadOnlyDictionary(Of String, GlmFamilySpecification)(byId)
    End Function

    Public Shared ReadOnly Property Count As Integer
        Get
            Return specifications.Count
        End Get
    End Property

    Public Shared Function Find(id As String) As GlmFamilySpecification
        Dim specification As GlmFamilySpecification = Nothing
        If id IsNot Nothing Then specifications.TryGetValue(id, specification)
        Return specification
    End Function

    ''' <summary>Resolve the diagnostic for a presentation culture without changing its code or field.</summary>
    Public Shared Function FaultMessage(fault As RegressionDiagnostic, Optional culture As CultureInfo = Nothing) As String
        If fault Is Nothing Then Throw New ArgumentNullException(NameOf(fault))
        Dim displayCulture = If(culture, CultureInfo.CurrentUICulture)
        Dim localized = If(faultMessages.GetString(fault.Code & "|" & fault.FieldPath, displayCulture),
                           faultMessages.GetString(fault.Code, displayCulture))
        If localized IsNot Nothing Then Return localized
        If displayCulture.TwoLetterISOLanguageName = "sk" Then Return faultMessages.GetString("fallback", displayCulture)
        Return fault.Message
    End Function

    Friend Shared Function GammaResponseDomainMessage() As String
        Return faultMessages.GetString("gamma.response.positive", CultureInfo.CurrentUICulture)
    End Function

    ''' <summary>Tests execution availability independently of the broader family and link contract.</summary>
    Public Shared Function OfficeFault(id As String, link As RegressionLink?) As RegressionDiagnostic
        Dim specification = Find(id)
        If specification Is Nothing Then Return Fault("family.unknown", "options.family", "Select a recognized GLM family.")
        Dim issue = CheckLink(specification, link)
        If issue IsNot Nothing Then Return issue
        Dim selected = link.GetValueOrDefault(specification.DefaultLink.GetValueOrDefault())
        If (id = PoissonId AndAlso selected = RegressionLink.Log) OrElse
           (id = GaussianId AndAlso selected = RegressionLink.Identity) OrElse
           (id = BinomialId AndAlso (selected = RegressionLink.Logit OrElse selected = RegressionLink.Probit)) OrElse
           (id = GammaId AndAlso (selected = RegressionLink.Inverse OrElse selected = RegressionLink.Log)) OrElse
           (id = NegativeBinomial2Id AndAlso selected = RegressionLink.Log) OrElse id = ZeroInflatedPoissonId Then Return Nothing
        If id = BinomialId Then
            Return Fault("link.office-binomial", "options.link", "Choose Logit or Probit for the Office Binomial GLM.")
        End If
        If id = GammaId Then
            Return Fault("link.office-gamma", "options.link", "Choose Inverse or Log for the Office Gamma GLM.")
        End If
        If id = NegativeBinomial2Id Then
            Return Fault("workflow.unavailable", "options.link", "The bounded NB2 estimator requires the log link.")
        End If
        Return Fault("workflow.unavailable", "options.family", "Choose a GLM family and link with an available Office workflow.")
    End Function

    ''' <summary>Bind the shared request profile. Host adapters supply their own existing defaults when they differ.</summary>
    Public Shared Function Bind(id As String, payload As RegressionRequest,
                                Optional role As GlmResponseRole = GlmResponseRole.FamilyResponse) As GlmFamilyBinding
        Dim specification = Find(id)
        Dim issue = CheckPayload(specification, payload, role)
        If issue IsNot Nothing Then Return New GlmFamilyBinding(specification, Nothing, role, issue)

        Dim o = payload.Options
        If specification.Kind = RegressionAnalysisKind.GeneralizedLinearModel Then o.Family = specification.Family
        If Not o.Link.HasValue Then o.Link = specification.DefaultLink
        If id = PoissonId AndAlso o.Link = RegressionLink.Log AndAlso Not o.WasSupplied("maximumIterations") Then
            o.ApplyIterationDefault(50)
        End If
        If id = FixedNegativeBinomialId AndAlso Not o.Dispersion.HasValue Then o.Dispersion = 1.0R
        Dim request As New RegressionRequest(payload.Kind, payload.ResponseKey, payload.Primary, o,
                                             payload.Offset, payload.Weights, payload.Logistic, payload.OptionsDefaulted)
        Dim validation = RegressionRequestPolicy.Validate(request)
        issue = validation.Diagnostics.FirstOrDefault(Function(problem) problem.Blocking)
        If issue Is Nothing Then issue = CheckResponse(request, specification, role)
        Return New GlmFamilyBinding(specification, If(issue Is Nothing, request, Nothing), role, issue)
    End Function

    Private Shared Function CheckPayload(specification As GlmFamilySpecification, payload As RegressionRequest,
                                         role As GlmResponseRole) As RegressionDiagnostic
        If specification Is Nothing Then Return Fault("family.unknown", "options.family", "Select a recognized GLM family.")
        If payload Is Nothing Then Return Fault("payload.invalid", "request", "Supply a complete typed GLM request.")
        Dim o = payload.Options
        If o.Family.HasValue AndAlso Not [Enum].IsDefined(GetType(RegressionFamily), o.Family.Value) Then
            Return Fault("family.unknown", "options.family", "Select a recognized GLM family.")
        End If
        Dim issue = CheckLink(specification, o.Link)
        If issue IsNot Nothing Then Return issue
        If payload.Kind <> specification.Kind OrElse (o.Family.HasValue AndAlso (Not specification.Family.HasValue OrElse o.Family.Value <> specification.Family.Value)) Then
            Return Fault("payload.invalid", "request", "The typed request does not match the selected family contract.")
        End If
        If o.Power.HasValue AndAlso o.Link.GetValueOrDefault() <> RegressionLink.Power Then Return Forbidden("power")
        If o.Dispersion.HasValue AndAlso specification.Id <> FixedNegativeBinomialId Then Return Forbidden("dispersion")
        If o.WasSupplied("emIterations") AndAlso specification.Id <> ZeroInflatedPoissonId Then Return Forbidden("emIterations")
        If specification.Id <> BinomialId AndAlso o.WasSupplied("classification") Then Return Forbidden("classification")
        If Not o.Classification Then
            For Each field In {"threshold", "thresholdTable", "calibration", "calibrationBins", "brier"}
                If o.WasSupplied(field) Then Return Forbidden(field)
            Next
        End If
        If o.WasSupplied("calibrationBins") AndAlso Not o.Calibration Then Return Forbidden("calibrationBins")
        If Not RegressionRequestPolicy.Finite(o.Alpha) Then Return Fault("numeric.nonfinite", "options.alpha", "Alpha must be finite and between 0 and 1.")
        If Not RegressionRequestPolicy.Finite(o.Epsilon) Then Return Fault("numeric.nonfinite", "options.epsilon", "Convergence epsilon must be positive and finite.")
        If o.Dispersion.HasValue AndAlso Not RegressionRequestPolicy.Finite(o.Dispersion.Value) Then
            Return Fault("numeric.nonfinite", "options.dispersion", "Enter a finite positive fixed dispersion.")
        End If
        If o.Classification AndAlso Not RegressionRequestPolicy.Finite(o.Threshold) Then
            Return Fault("numeric.nonfinite", "options.threshold", "Enter a finite classification threshold between 0 and 1.")
        End If
        If specification.Id = NegativeBinomial2Id AndAlso o.Link.HasValue AndAlso o.Link.Value <> RegressionLink.Log Then
            Return Fault("workflow.unavailable", "options.link", "The bounded NB2 estimator requires the log link.")
        End If
        If payload.Logistic IsNot Nothing AndAlso specification.Id <> ZeroInflatedPoissonId Then
            Return Fault("roles.incompatible", "logistic", "Use a separate zero component only for ZIP.")
        End If
        If payload.Weights IsNot Nothing AndAlso specification.Id = ZeroInflatedPoissonId Then
            Return Fault("roles.incompatible", "weights", "Remove prior weights for ZIP.")
        End If
        If o.Link = RegressionLink.Power Then
            If Not o.Power.HasValue Then Return Fault("value.required", "options.power", "Enter a power-link exponent.")
            If Not RegressionRequestPolicy.Finite(o.Power.Value) Then Return Fault("numeric.nonfinite", "options.power", "Enter a finite power-link exponent.")
            If o.Power.Value = 0 Then Return Fault("value.domain", "options.power", "Enter a nonzero power-link exponent.")
        End If
        If Not [Enum].IsDefined(GetType(GlmResponseRole), role) OrElse
            (role <> GlmResponseRole.FamilyResponse AndAlso specification.Id <> BinomialId) Then
            Return Fault("roles.incompatible", "response", "Choose a response role supported by this family.")
        End If
        If role = GlmResponseRole.GroupedTrials Then
            Return Fault("workflow.unavailable", "response.trials", "Grouped trial counts have no shared request mapping. Use a binary response or a proportion with separately specified prior weights.")
        End If
        If role = GlmResponseRole.Proportion AndAlso o.Classification Then
            Return Fault("roles.incompatible", "options.classification", "Classification requires a binary response role.")
        End If
        Return Nothing
    End Function

    Private Shared Function CheckResponse(request As RegressionRequest, specification As GlmFamilySpecification,
                                          role As GlmResponseRole) As RegressionDiagnostic
        Dim binary = role = GlmResponseRole.BinaryEvent OrElse request.Options.Classification
        Dim boundedNb2 = specification.Id = NegativeBinomial2Id
        Dim poissonLog = specification.Id = PoissonId AndAlso request.Options.Link = RegressionLink.Log
        If poissonLog AndAlso request.Options.MaximumIterations > 10000 Then
            Return Fault("value.domain", "options.maximumIterations", "Enter an iteration limit from 1 to 10,000.")
        End If
        If Not binary AndAlso specification.Id <> GammaId AndAlso Not boundedNb2 AndAlso Not poissonLog Then Return Nothing
        Dim data = request.Primary.Data, rows = request.Primary.RowIds
        If boundedNb2 Then
            Dim n = data.GetLength(0), p = data.GetLength(1) - 1 + If(request.Primary.Effects.IncludeIntercept, 1, 0)
            If n < 2 OrElse n > 1024 OrElse p < 1 OrElse p > 16 OrElse n <= p Then
                Return Fault("dimensions", "primary.data", "Use 2 to 1,024 rows, 1 to 16 parameters and more rows than parameters for NB2.")
            End If
            If request.Options.MaximumIterations < 8 Then Return Fault("value.domain", "options.maximumIterations", "Use at least eight iterations for NB2.")
            If request.Weights IsNot Nothing Then
                Dim total = request.Weights.Values.Sum()
                If Not RegressionRequestPolicy.Finite(total) OrElse total <= 0 Then
                    Return Fault("value.domain", "weights", "Use finite positive total prior weight for NB2.")
                End If
            End If
        End If
        Dim countWork As Double = 0
        For row As Integer = 0 To data.GetLength(0) - 1
            Dim value = data(row, 0)
            If poissonLog AndAlso Not ValidOfficeCount(value) Then
                Return New RegressionDiagnostic("poisson-log.count", "primary.response", "A count must be a nonnegative whole number below 2^53.", rows(row), request.ResponseKey)
            End If
            If boundedNb2 Then
                countWork += value
                If value > 4096 OrElse value <> Math.Floor(value) OrElse countWork > 65536 Then
                    Return New RegressionDiagnostic("regression.value.domain", "primary.response", "Use integer counts from 0 to 4,096 and a total count at most 65,536 for NB2.", rows(row), request.ResponseKey)
                End If
            End If
            If binary AndAlso value <> 0 AndAlso value <> 1 Then
                Return New RegressionDiagnostic("regression.value.domain", "primary.response", "Use 0 or 1 for a binary event.", rows(row), request.ResponseKey)
            End If
            If specification.Id = GammaId AndAlso value <= 0 Then
                Return New RegressionDiagnostic("regression.value.domain", "primary.response", "Gamma requires a positive response for finite deviance.", rows(row), request.ResponseKey)
            End If
        Next
        Return Nothing
    End Function

    Private Shared Function CheckLink(specification As GlmFamilySpecification, link As RegressionLink?) As RegressionDiagnostic
        If Not link.HasValue Then Return Nothing
        If Not [Enum].IsDefined(GetType(RegressionLink), link.Value) Then
            Return Fault("link.unknown", "options.link", "Select a recognized GLM link.")
        End If
        If Not specification.Family.HasValue Then Return Forbidden("link")
        If Not specification.SupportedLinks.Contains(link.Value) Then
            Return Fault("link.incompatible", "options.link", "Choose a link supported by the selected family.")
        End If
        Return Nothing
    End Function

    Private Shared Function Forbidden(field As String) As RegressionDiagnostic
        Return Fault("options.forbidden", "options." & field, "Clear the option or select a model that supports it.")
    End Function

    Private Shared Function Fault(code As String, field As String, message As String) As RegressionDiagnostic
        Return New RegressionDiagnostic("regression." & code, field, message)
    End Function

    Friend Shared Function ValidOfficeCount(value As Double) As Boolean
        Return value >= 0 AndAlso value = Math.Truncate(value) AndAlso value < 9007199254740992.0R
    End Function
End Class
