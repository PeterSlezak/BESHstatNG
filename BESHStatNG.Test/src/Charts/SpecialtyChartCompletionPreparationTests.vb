Option Explicit On
Option Strict On
Imports BESHStatNG.Excel.Common.ChartPreparation
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports SpecialtyChartPreparationReferenceFixtures
<TestClass>
Public Class SpecialtyChartCompletionPreparationTests
    Private Shared Function Host(family As String) As Type
        Dim names As New Collections.Generic.Dictionary(Of String, String) From {{"Bullet", "BulletChartExcel"}, {"Sankey", "SankeyPlotExcel"}, {"Cdf", "CumulativeDistributionPlotExcel"}, {"Dumbbell", "DumbbellPlotExcel"}, {"Ladder", "LadderPlotExcel"}, {"Hull", "ConvexHullPlotExcel"}, {"Polar", "PolarPlotExcel"}, {"Spc", "graphics.SpcControlChartExcel"}}
        Return GetType(CumulativeDistributionPlotExcel).Assembly.GetType("BESHStatNG." & names(family), True)
    End Function
    Private Shared Function Invoke(method As MethodInfo, args As Object(), ByRef errorName As String) As Object
        errorName = "None"
        Try
            Return method.Invoke(Nothing, args)
        Catch ex As TargetInvocationException
            Dim arg = TryCast(ex.InnerException, ArgumentException)
            errorName = ex.InnerException.GetType().FullName & ":" & If(arg Is Nothing, "", arg.ParamName)
            Return Nothing
        End Try
    End Function
    Public Shared Sub EqualResult(expected As Object, actual As Object)
        If expected Is Nothing Then
            Assert.IsNull(actual) : Return
        End If
        Assert.IsNotNull(actual)
        If TypeOf expected Is String OrElse TypeOf expected Is Boolean OrElse TypeOf expected Is Integer Then
            Assert.AreEqual(expected, actual)
        ElseIf TypeOf expected Is Double Then
            SpecialtyPlotGeometryCompatibilityTests.EqualBits(New Double() {CDbl(expected)}, New Double() {CDbl(actual)})
        Else
            Dim fields = expected.GetType().GetFields(BindingFlags.Public Or BindingFlags.Instance)
            Assert.IsTrue(fields.Length > 0, "No scalar projection fields compared")
            For Each f In fields
                Dim actualField = actual.GetType().GetField(f.Name, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Instance)
                Dim obtained = If(actualField IsNot Nothing, actualField.GetValue(actual), actual.GetType().GetProperty(f.Name).GetValue(actual, Nothing))
                EqualResult(f.GetValue(expected), obtained)
            Next
        End If
    End Sub
    <DataTestMethod><DataRow("Bullet", "")><DataRow("Bullet", "sk-SK")><DataRow("Sankey", "")><DataRow("Sankey", "sk-SK")><DataRow("Cdf", "")><DataRow("Cdf", "sk-SK")><DataRow("Dumbbell", "")><DataRow("Dumbbell", "sk-SK")><DataRow("Ladder", "")><DataRow("Ladder", "sk-SK")><DataRow("Hull", "")><DataRow("Hull", "sk-SK")><DataRow("Polar", "")><DataRow("Polar", "sk-SK")><DataRow("Spc", "")><DataRow("Spc", "sk-SK")>
    Public Sub ActualAdaptersMatchFrozenAxisTextMembers(family As String, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim legacy = GetType(SpecialtyChartPreparationCases).Assembly.GetType("SpecialtyChartPreparationReferenceFixtures.Legacy" & family & "Preparation", True)
            Dim adapter = Host(family)
            For Each method In legacy.GetMethods(BindingFlags.Public Or BindingFlags.Static).Where(Function(m) Not m.Name.StartsWith("IsFinite", StringComparison.Ordinal))
                Dim owner = If(family = "Spc" AndAlso (method.Name = "NormalizeText" OrElse method.Name = "NormalizeNumberFormat"), adapter.Assembly.GetType("BESHStatNG.graphics.SpcControlChartAppearanceOptions", True), adapter)
                Dim currentName = method.Name
                Select Case family & "." & method.Name
                    Case "Bullet.BuildAutomaticNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.BulletChartPreparation) : currentName = "BuildAutomaticNumberFormat"
                    Case "Bullet.Clip01" : owner = GetType(Global.BESHStatNG.Core.BulletMeasuredGeometryCore) : currentName = "Clip01"
                    Case "Bullet.FormatNumeric" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.BulletChartPreparation) : currentName = "FormatNumeric"
                    Case "Bullet.RequiredDecimalPlaces" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.BulletChartPreparation) : currentName = "RequiredDecimalPlaces"
                    Case "Bullet.ResolveNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.BulletChartPreparation) : currentName = "ResolveNumberFormat"
                    Case "Cdf.AutomaticNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.CdfChartPreparation) : currentName = "AutomaticNumberFormat"
                    Case "Cdf.DistributionShortName" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.CdfChartPreparation) : currentName = "DistributionShortName"
                    Case "Cdf.ResolveGroupLegendName" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.CdfChartPreparation) : currentName = "ResolveGroupLegendName"
                    Case "Dumbbell.CeilingToStep" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "CeilingToStep"
                    Case "Dumbbell.FloorToStep" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "FloorToStep"
                    Case "Dumbbell.NiceStep125" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "NiceStep125"
                    Case "Dumbbell.ResolveSeriesName" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "ResolveSeriesName"
                    Case "Dumbbell.ResolveXAxisNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "ResolveXAxisNumberFormat"
                    Case "Dumbbell.SuggestedHeight" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.DumbbellChartPreparation) : currentName = "SuggestedHeight"
                    Case "Ladder.CeilingToStep" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.LadderChartPreparation) : currentName = "CeilingToStep"
                    Case "Ladder.FloorToStep" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.LadderChartPreparation) : currentName = "FloorToStep"
                    Case "Ladder.FormatEndpointValue" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.LadderChartPreparation) : currentName = "FormatEndpointValue"
                    Case "Ladder.NiceStep125" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.LadderChartPreparation) : currentName = "NiceStep125"
                    Case "Ladder.ResolveYAxisNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.LadderChartPreparation) : currentName = "ResolveYAxisNumberFormat"
                    Case "Ladder.SpreadLabelPositions" : owner = GetType(Global.BESHStatNG.Core.LadderLabelGeometryCore) : currentName = "SpreadLabelPositions"
                    Case "Spc.NormalizeNumberFormat" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation) : currentName = "NormalizeNumberFormat"
                    Case "Spc.NormalizeText" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation) : currentName = "NormalizeText"
                    Case "Spc.PanelSupportsSpecificationLimits" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation) : currentName = "PanelSupportsSpecificationLimits"
                    Case "Spc.ResolveValueAxisTitle" : owner = GetType(Global.BESHStatNG.Excel.Common.ChartPreparation.SpcChartPreparation) : currentName = "ResolveValueAxisTitle"
                End Select
                Dim current = owner.GetMethod(currentName, BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
                Assert.IsNotNull(current, family & method.Name)
                For index As Integer = 0 To 159
                    Dim expectedError As String = Nothing, actualError As String = Nothing
                    Dim expected = Invoke(method, SpecialtyChartPreparationCases.Arguments(method, index), expectedError)
                    Dim actual = Invoke(current, SpecialtyChartPreparationCases.Arguments(method, index), actualError)
                    Assert.AreEqual(expectedError, actualError, family & method.Name & index)
                    If expectedError = "None" Then EqualResult(expected, actual)
                Next
            Next
        Finally
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub
    <DataTestMethod><DataRow("Bullet")><DataRow("Sankey")><DataRow("Cdf")><DataRow("Dumbbell")><DataRow("Ladder")><DataRow("Hull")><DataRow("Polar")><DataRow("Spc")>
    Public Sub CurrentAppearanceIsSnapshottedPerCall(family As String)
        Dim hostType = Host(family), snapshot = hostType.GetMethod("Snapshot" & family & "Settings", BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static)
        If snapshot Is Nothing Then Return
        Dim appearance = Activator.CreateInstance(snapshot.GetParameters()(0).ParameterType)
        Dim before = snapshot.Invoke(Nothing, New Object() {appearance})
        For Each p In before.GetType().GetProperties()
            Assert.IsNull(p.GetSetMethod(), "Public setting setters are forbidden")
            Dim original = p.GetValue(before, Nothing), native = appearance.GetType().GetProperty(p.Name)
            If native.PropertyType Is GetType(String) Then native.SetValue(appearance, "changed", Nothing)
            If native.PropertyType Is GetType(Boolean) Then native.SetValue(appearance, Not CBool(original), Nothing)
            Assert.AreEqual(original, p.GetValue(before, Nothing), p.Name)
        Next
        Dim after = snapshot.Invoke(Nothing, New Object() {appearance})
        Assert.AreNotSame(before, after)
    End Sub
End Class
