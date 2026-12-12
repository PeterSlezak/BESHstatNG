Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.Serialization
Imports System.Windows.Forms
Imports BESHStatNG
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class SampleSizeNativeFrameworkTests
    Public Shared Iterator Function Variants() As IEnumerable(Of Object())
        For Each method As SampleSizePlanningMethod In [Enum].GetValues(GetType(SampleSizePlanningMethod))
            For Each culture In {"", "en-US", "sk-SK"}
                Yield {CInt(method), culture}
            Next
        Next
    End Function

    <DataTestMethod, DynamicData(NameOf(Variants), DynamicDataSourceType.Method)>
    Public Sub ActualNativeRunAppendsTwiceWithExactLegacyParagraphs(methodValue As Integer, culture As String)
        Dim saved = CultureInfo.CurrentCulture
        Dim controls As New List(Of Control)
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            Dim method = CType(methodValue, SampleSizePlanningMethod)
            Dim values = SampleSizePlanningDefaults.Inputs(method)
            ' Only the Excel-dependent constructor is bypassed. The shipping Run method and real controls execute.
            Dim form = DirectCast(FormatterServices.GetUninitializedObject(GetType(Ui12SampleSizeTtestSingleProp)), Ui12SampleSizeTtestSingleProp)
            Dim textboxes = Enumerable.Range(0, 4).Select(Function(i) New TextBox With {.Text = ""}).ToArray()
            Dim names = {"tbMeanDiff", "tbSD", "tbKappa", "tbCustom4"}
            Dim effective = DirectCast(values.Clone(), Double())
            If method = SampleSizePlanningMethod.CoxEventCountBinaryCovariate OrElse method = SampleSizePlanningMethod.CoxEventCountContinuousCovariate Then
                effective = {values(0), values(1), values(3), values(2)}
            End If
            For i = 0 To textboxes.Length - 1
                If i < effective.Length Then textboxes(i).Text = effective(i).ToString("R", CultureInfo.CurrentCulture)
                Assign(form, names(i), textboxes(i))
                controls.Add(textboxes(i))
            Next
            Dim alpha As New NumericUpDown With {.DecimalPlaces = 3, .Minimum = 0.001D, .Maximum = 0.999D, .Value = 0.05D}
            Dim beta As New NumericUpDown With {.DecimalPlaces = 3, .Minimum = 0.001D, .Maximum = 0.999D, .Value = 0.2D}
            Dim output As New TextBox With {.Multiline = True}
            Dim choice As New ComboBox
            Dim selected = If(method.ToString().StartsWith("NonInferiority", StringComparison.Ordinal), "Noninferiority",
                If(method.ToString().StartsWith("Equivalence", StringComparison.Ordinal), "Equivalence",
                If(method = SampleSizePlanningMethod.CoxEventCountContinuousCovariate, "Continuous Covariate", "Superiority")))
            choice.Items.Add(selected)
            choice.SelectedIndex = 0
            Assign(form, "spinBtnAlpha", alpha)
            Assign(form, "spinBtnBeta", beta)
            Assign(form, "tbOutput", output)
            Assign(form, "cbHypothesisType", choice)
            controls.AddRange({alpha, beta, output, choice})
            Dim owner = SampleSizePlanningDescriptions.Describe(method).Family
            Dim runName As String
            Select Case owner
                Case SampleSizeFamily.PairedT : runName = "RunPTtest"
                Case SampleSizeFamily.UnpairedT : runName = "RunUPTtest"
                Case SampleSizeFamily.SingleProportion : runName = "RunSingleProp"
                Case SampleSizeFamily.IndependentProportions : runName = "RunIndependentProp"
                Case SampleSizeFamily.LogRank : runName = "RunLogRank"
                Case SampleSizeFamily.Cox : runName = "RunCox"
                Case SampleSizeFamily.Icc : runName = "RunICC"
                Case Else : runName = "RunBlandAltman"
            End Select
            Dim request As New SampleSizePlanningRequest(method, 0.05, If(method = SampleSizePlanningMethod.BlandAltmanLoASampleSize, Double.NaN, 0.2), values,
                observationsPerSubject:=If(method = SampleSizePlanningMethod.IccHypothesisTestSampleSize, 2, 0))
            Dim expected = SampleSizePlanningPolicy.Calculate(request).Text
            Dim run = GetType(Ui12SampleSizeTtestSingleProp).GetMethod(runName, BindingFlags.Instance Or BindingFlags.NonPublic)
            run.Invoke(form, Nothing)
            Assert.AreEqual(expected, output.Text)
            run.Invoke(form, Nothing)
            Assert.AreEqual(expected & expected, output.Text)
            Dim writes As New List(Of String)
            Ui12SampleSizeTtestSingleProp.SavePlanningLines("Native planning", output.Lines,
                Sub() writes.Add("new worksheet"),
                Sub(row, column, value) writes.Add(row.ToString(CultureInfo.InvariantCulture) & "/" & column.ToString(CultureInfo.InvariantCulture) & "=" & value))
            Assert.AreEqual("new worksheet", writes(0))
            Assert.AreEqual("1/1=Native planning", writes(1))
            CollectionAssert.AreEqual(output.Lines, writes.Skip(2).Select(Function(value) value.Substring(value.IndexOf("="c) + 1)).ToArray())
        Finally
            For Each control In controls
                control.Dispose()
            Next
            CultureInfo.CurrentCulture = saved
        End Try
    End Sub

    Private Shared Sub Assign(form As Ui12SampleSizeTtestSingleProp, name As String, value As Object)
        GetType(Ui12SampleSizeTtestSingleProp).GetProperty(name, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public).SetValue(form, value)
    End Sub
End Class
