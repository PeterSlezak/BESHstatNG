Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core.StatisticalProcessControl
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableSpcMultivariateTransportTests
    <DataTestMethod> <DataRow(0)> <DataRow(1)> <DataRow(2)> <DataRow(3)> <DataRow(4)> <DataRow(5)>
    Public Sub ActualMultivariateFitProjectionAndPanelIntentRetainRolesAndGaps(index As Integer)
        Dim input = MultivariateControlChartProjectionFixture.Input(index)
        Dim request = MultivariateControlChartPreparationFixture.Prepare(input, True)
        Dim fit = SpcMultivariate.Fit(request), report As New SpcMultivariateReportProjection(fit)
        Dim payload = SpcMultivariateChartProjectionPolicy.Prepare(report, New SpcMultivariateChartIntent("", "", report.Family.Caption))
        Dim panelOrdinal As Integer = 0
        For Each panel In payload.ProjectSeries(index Mod 2 = 0).Panels
            Dim original As New SpcPanelPresentation(panel, payload.RenderingResult.Request.SpecificationLimits, index Mod 4, True, True, True, True, False)
            Dim json = PortableOutputCodec.WriteSpcPanel(original), restored = PortableOutputCodec.ReadSpcPanel(json)
            Assert.AreEqual(original.IncludesBands, restored.IncludesBands)
            Assert.AreEqual(original.Series.Count, restored.Series.Count)
            For i = 0 To original.Series.Count - 1
                Dim a = original.Series(i), b = restored.Series(i)
                Assert.AreEqual(a.Role, b.Role) : Assert.AreEqual(a.Name, b.Name)
                Assert.AreEqual(a.LastValueOrdinal, b.LastValueOrdinal)
                Assert.AreEqual(a.ShowLimitLabel, b.ShowLimitLabel) : Assert.AreEqual(a.HideLegend, b.HideLegend)
                Dim x = a.Values, y = b.Values
                Assert.AreEqual(x.Length, y.Length)
                For j = 0 To x.Length - 1
                    Assert.AreEqual(x(j).HasValue, y(j).HasValue)
                    If x(j).HasValue Then Assert.AreEqual(BitConverter.DoubleToInt64Bits(x(j).Value), BitConverter.DoubleToInt64Bits(y(j).Value))
                Next
            Next
            Assert.AreEqual(json, PortableOutputCodec.WriteSpcPanel(restored))
            Dim directory = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
            If Not String.IsNullOrEmpty(directory) Then
                directory = Path.Combine(directory, If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10"))
                System.IO.Directory.CreateDirectory(directory)
                File.WriteAllText(Path.Combine(directory, "spc-multivariate-" & index.ToString(Globalization.CultureInfo.InvariantCulture) & "-panel-" & panelOrdinal.ToString(Globalization.CultureInfo.InvariantCulture) & ".json"), json)
            End If
            panelOrdinal += 1
        Next
    End Sub
End Class
