Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.StatisticalProcessControl
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class MultivariateControlChartProjectionAdapterTests
    Private Shared Function Calls(method As MethodInfo) As List(Of MethodBase)
        Dim bytes = method.GetMethodBody().GetILAsByteArray(), values As New List(Of MethodBase)
        For offset = 0 To bytes.Length - 5
            If bytes(offset) <> &H28 AndAlso bytes(offset) <> &H6F AndAlso bytes(offset) <> &H73 Then Continue For
            Try
                values.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes, offset + 1)))
            Catch ex As ArgumentException
                'Only actual metadata-token instructions can resolve.
            End Try
        Next
        Return values
    End Function
    <DataTestMethod><DataRow("BuildSummaryTables")><DataRow("BuildModelTables")><DataRow("BuildChartDataTable")><DataRow("BuildSignalsTable")><DataRow("BuildDiagnosticTables")><DataRow("BuildAuditTables")>
    Public Sub CompiledShippingReportWrappersConsumePortableBuilders(name As String)
        Dim method = GetType(BESHStatNG.Ui22MultivariateControlCharts).GetMethod(name, BindingFlags.Instance Or BindingFlags.NonPublic)
        Assert.IsNotNull(method)
        Assert.IsTrue(Calls(method).Any(Function(m) m.DeclaringType = GetType(SpcMultivariateReportProjection) AndAlso m.Name = name))
    End Sub
    <TestMethod>
    Public Sub CompiledShippingWorkbookUsesOneProjectionAndFourArgumentRendererSeam()
        Dim owner = GetType(BESHStatNG.Ui22MultivariateControlCharts)
        Dim writer = Calls(owner.GetMethod("WriteResultsToNewWorkbook", BindingFlags.Instance Or BindingFlags.NonPublic))
        Assert.AreEqual(1, writer.Where(Function(m) m.DeclaringType = GetType(SpcMultivariateReportProjection) AndAlso m.IsConstructor).Count())
        Assert.IsTrue(writer.Any(Function(m) m.DeclaringType = GetType(SpcMultivariateChartPayload) AndAlso m.Name = "ProjectSeries"))
        Assert.IsTrue(writer.Any(Function(m) m.DeclaringType = GetType(WorksheetReportSession) AndAlso m.Name = "PublishWorkbook"))
        Assert.IsFalse(writer.Any(Function(m) m.Name = "AddCharts" OrElse m.Name = "CreateResultWorkbook"))
        Dim callbacks = owner.GetNestedTypes(BindingFlags.NonPublic).
            SelectMany(Function(item) item.GetMethods(BindingFlags.NonPublic Or BindingFlags.Public Or BindingFlags.Instance Or BindingFlags.DeclaredOnly)).
            Where(Function(item) item.GetMethodBody() IsNot Nothing).
            SelectMany(Function(item) Calls(item)).
            Where(Function(item) item.DeclaringType = GetType(BESHStatNG.graphics.SpcControlChartExcel) AndAlso
                item.Name = "AddCharts" AndAlso item.GetParameters().Length = 5).ToArray()
        Assert.AreEqual(1, callbacks.Length)
        Dim chart = Calls(owner.GetMethod("BuildChartRenderingResult", BindingFlags.Instance Or BindingFlags.NonPublic))
        Assert.IsTrue(chart.Any(Function(m) m.DeclaringType = GetType(SpcMultivariateChartProjectionPolicy) AndAlso m.Name = "Prepare"))
    End Sub
    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)>
    Public Sub ActualNativeMarshallingConsumesPreparedCategoriesAndTenChannelsWithoutChartObjects(id As Integer)
        Dim input = MultivariateControlChartProjectionFixture.Input(id), fit = SpcMultivariate.Fit(MultivariateControlChartPreparationFixture.Prepare(input, True))
        Dim payload = SpcMultivariateChartProjectionPolicy.Prepare(New SpcMultivariateReportProjection(fit), New SpcMultivariateChartIntent("", " axis ", MultivariateControlChartProjectionLegacyProjection.ChartTypeText(input.Chart)))
        Dim flags = BindingFlags.Static Or BindingFlags.NonPublic, renderer = GetType(BESHStatNG.graphics.SpcControlChartExcel)
        For Each useSequence As Boolean In {False, True}
            Dim projection = payload.ProjectSeries(useSequence)
            Dim actual = DirectCast(renderer.GetMethod("MarshalChartCategories", flags).Invoke(Nothing, New Object() {projection}), Object())
            Dim axis = ControlChartRenderingLegacyRenderer.BuildSharedAxisContext(payload.RenderingResult, New ControlChartRenderingLegacyRenderer.SpcControlChartAppearanceOptions With {.UseSequenceValuesForHorizontalAxis = useSequence})
            Assert.AreEqual(MultivariateControlChartPreparationFixture.Hash(axis.Categories), MultivariateControlChartPreparationFixture.Hash(actual))
            For Each panel In projection.Panels
                For Each channel In panel.Channels
                    Dim values = DirectCast(renderer.GetMethod("MarshalChartValues", flags).Invoke(Nothing, New Object() {channel}), Object())
                    For i = 0 To values.Length - 1
                        Assert.AreEqual(channel(i).HasValue, values(i) IsNot Nothing)
                        If channel(i).HasValue Then Assert.AreEqual(MultivariateControlChartPreparationFixture.Bits(channel(i).Value), MultivariateControlChartPreparationFixture.Bits(CDbl(values(i))))
                    Next
                Next
            Next
        Next
    End Sub
End Class
