Option Explicit On
Option Strict On
Imports System
Imports System.IO
Imports System.Globalization
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass> <DoNotParallelize>
Public Class PortableFixtureReaderTests
    Private Shared Function Rewrite(json As String) As String
        Const prefix As String = "{""schema"":"""
        Assert.IsTrue(json.StartsWith(prefix, StringComparison.Ordinal), "These are exact canonical emitted fixtures, not a second JSON parser.")
        Dim schema = json.Substring(prefix.Length, json.IndexOf(""""c, prefix.Length) - prefix.Length)
        Select Case schema
            Case "beshstat.output.document" : Return PortableOutputCodec.WriteDocument(PortableOutputCodec.ReadDocument(json))
            Case "beshstat.plot.scatter" : Return PortableOutputCodec.WritePlot(PortableOutputCodec.ReadPlot(json))
            Case "beshstat.plot.mcp" : Return PortableOutputCodec.WriteMcp(PortableOutputCodec.ReadMcp(json))
            Case "beshstat.plot.normal-detrended" : Return PortableOutputCodec.WriteDetrendedNormalPlot(PortableOutputCodec.ReadDetrendedNormalPlot(json))
            Case "beshstat.plot.ks" : Return PortableOutputCodec.WriteKolmogorovSmirnovPlot(PortableOutputCodec.ReadKolmogorovSmirnovPlot(json))
            Case "beshstat.plot.grubbs" : Return PortableOutputCodec.WriteGrubbs(PortableOutputCodec.ReadGrubbs(json))
            Case "beshstat.plot.symmetry" : Return PortableOutputCodec.WriteSymmetryPlot(PortableOutputCodec.ReadSymmetryPlot(json))
            Case "beshstat.plot.cochran" : Return PortableOutputCodec.WriteCochranPlot(PortableOutputCodec.ReadCochranPlot(json))
            Case "beshstat.plot.histogram" : Return PortableOutputCodec.WriteHistogram(PortableOutputCodec.ReadHistogram(json))
            Case "beshstat.plot.categorical-histogram" : Return PortableOutputCodec.WriteCategoricalHistogram(PortableOutputCodec.ReadCategoricalHistogram(json))
            Case "beshstat.plot.kaplan-meier" : Return PortableOutputCodec.WriteKaplanMeier(PortableOutputCodec.ReadKaplanMeier(json))
            Case "beshstat.plot.spc-panel" : Return PortableOutputCodec.WriteSpcPanel(PortableOutputCodec.ReadSpcPanel(json))
            Case "beshstat.result.intervals" : Return PortableOutputCodec.WriteIntervals(PortableOutputCodec.ReadIntervals(json))
            Case "beshstat.plot.correspondence" : Return PortableOutputCodec.WriteCorrespondence(PortableOutputCodec.ReadCorrespondence(json))
            Case "beshstat.plot.components" : Return PortableOutputCodec.WriteComponents(PortableOutputCodec.ReadComponents(json))
            Case "beshstat.plot.violin-connections" : Return PortableOutputCodec.WriteViolinConnections(PortableOutputCodec.ReadViolinConnections(json))
            Case "beshstat.plot.paired-differences" : Return PortableOutputCodec.WritePairedDifferences(PortableOutputCodec.ReadPairedDifferences(json))
            Case "beshstat.plot.friedman" : Return PortableOutputCodec.WriteFriedmanPlot(PortableOutputCodec.ReadFriedmanPlot(json))
            Case "beshstat.result.metrics" : Return PortableOutputCodec.WriteMetrics(PortableOutputCodec.ReadMetrics(json))
            Case Else : Throw New InvalidOperationException("Unknown prospective fixture profile: " & schema)
        End Select
    End Function
    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")> <DataRow("de-DE")>
    Public Sub CurrentConsumersReadProspectiveProducerFixturesExactly(culture As String)
        Dim directory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "TypedOutput")
        Assert.IsTrue(System.IO.Directory.Exists(directory))
        Dim files = System.IO.Directory.GetFiles(directory, "*.json")
        Assert.IsTrue(files.Length >= 180, "The independently field-checked producer fixtures must be present.")
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture) : CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(culture)
            For Each path In files
                Dim json = File.ReadAllText(path)
                Assert.AreEqual(json, Rewrite(json), System.IO.Path.GetFileName(path))
            Next
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub
End Class
