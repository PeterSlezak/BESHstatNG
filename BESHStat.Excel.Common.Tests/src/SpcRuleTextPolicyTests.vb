Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.StatisticalProcessControl
Imports Microsoft.VisualStudio.TestTools.UnitTesting

'Expected literal mappings/errors are the accepted pre-extraction Windows contract,
'independently exercised in the frozen 393+45 SPC checkpoint reference cases.
<TestClass>
Public Class SpcRuleTextPolicyTests
    Private Shared Iterator Function LiteralMappings() As IEnumerable(Of Object())
        Yield New Object() {"ParseRuleKind", "beyond sigma", SpcRuleKind.BeyondSigma}
        Yield New Object() {"ParseRuleKind", "k of m beyond sigma", SpcRuleKind.KOfMConsecutiveBeyondSigma}
        Yield New Object() {"ParseRuleKind", "run on one side", SpcRuleKind.RunOnOneSide}
        Yield New Object() {"ParseRuleKind", "monotonic trend", SpcRuleKind.MonotonicTrend}
        Yield New Object() {"ParseRuleKind", "alternating", SpcRuleKind.Alternating}
        Yield New Object() {"ParseRuleKind", "all within sigma", SpcRuleKind.AllWithinSigma}
        Yield New Object() {"ParseRuleKind", "all beyond sigma on both sides", SpcRuleKind.AllBeyondSigmaOnBothSides}
        Yield New Object() {"ParseRuleSide", "either side", SpcRuleSide.EitherSide}
        Yield New Object() {"ParseRuleSide", "upper side only", SpcRuleSide.UpperSideOnly}
        Yield New Object() {"ParseRuleSide", "lower side only", SpcRuleSide.LowerSideOnly}
        Yield New Object() {"ParseRuleScope", "location panels", SpcRuleScope.LocationPanels}
        Yield New Object() {"ParseRuleScope", "dispersion panels", SpcRuleScope.DispersionPanels}
        Yield New Object() {"ParseRuleScope", "attribute panels", SpcRuleScope.AttributePanels}
        Yield New Object() {"ParseRuleScope", "time-weighted panels", SpcRuleScope.TimeWeightedPanels}
        Yield New Object() {"ParseRuleScope", "location and attribute panels", SpcRuleScope.LocationAndAttributePanels}
        Yield New Object() {"ParseRuleScope", "all shewhart panels", SpcRuleScope.AllShewhartPanels}
        Yield New Object() {"ParseRuleScope", "all panels", SpcRuleScope.All}
    End Function

    Public Shared Iterator Function Mappings() As IEnumerable(Of Object())
        For Each culture In New String() {"", "en-US", "sk-SK"}
            For Each row In LiteralMappings()
                Yield New Object() {row(0), row(1), row(2), culture}
            Next
        Next
    End Function

    Public Shared Iterator Function Rejections() As IEnumerable(Of Object())
        For Each culture In New String() {"", "en-US", "sk-SK"}
            For Each name In New String() {"ParseRuleKind", "ParseRuleSide", "ParseRuleScope"}
                For Each value In New String() {Nothing, "", "   ", "unknown", "0"}
                    Yield New Object() {name, value, culture}
                Next
            Next
        Next
    End Function

    Public Shared Function Parse(name As String, value As String) As Object
        Select Case name
            Case "ParseRuleKind" : Return SpcDialogOptionTextPolicy.ParseRuleKind(value)
            Case "ParseRuleSide" : Return SpcDialogOptionTextPolicy.ParseRuleSide(value)
            Case "ParseRuleScope" : Return SpcDialogOptionTextPolicy.ParseRuleScope(value)
            Case Else : Throw New ArgumentException("Unknown parser contract.", NameOf(name))
        End Select
    End Function

    Public Shared Sub AssertRejected(name As String, value As String, action As Action)
        If value Is Nothing Then
            Assert.ThrowsException(Of NullReferenceException)(action)
            Return
        End If
        Dim expected As String
        Select Case name
            Case "ParseRuleKind" : expected = "Select a valid rule pattern."
            Case "ParseRuleSide" : expected = "Select a valid rule side."
            Case "ParseRuleScope" : expected = "Select a valid rule scope."
            Case Else : Throw New ArgumentException("Unknown parser contract.", NameOf(name))
        End Select
        Assert.AreEqual(expected, Assert.ThrowsException(Of ArgumentException)(action).Message)
    End Sub

    <DataTestMethod, DynamicData(NameOf(Mappings), DynamicDataSourceType.Method)>
    Public Sub AcceptedRuleTextMapsToIndependentTypedValues(name As String, value As String, expected As Object, culture As String)
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            For Each candidateText As String In New String() {value, "  " & value.ToUpperInvariant() & "  ", vbTab & value & vbTab}
                Assert.AreEqual(expected, Parse(name, candidateText))
            Next
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub

#If NETCOREAPP Then
    <DataTestMethod, DynamicData(NameOf(Rejections), DynamicDataSourceType.Method)>
    Public Sub InvalidAndNullRuleTextRetainsExactErrorContract(name As String, value As String, culture As String)
#Else
    <DataTestMethod, DynamicData(NameOf(Rejections), DynamicDataSourceType.Method, DynamicDataDisplayName:=NameOf(TypedTestCaseDisplay.GetDisplayName), DynamicDataDisplayNameDeclaringType:=GetType(TypedTestCaseDisplay))>
    Public Sub InvalidAndNullRuleTextRetainsExactErrorContract(name As String, value As String, culture As String)
#End If
        Dim prior = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            AssertRejected(name, value, Sub() Parse(name, value))
        Finally
            CultureInfo.CurrentCulture = prior
        End Try
    End Sub
End Class
