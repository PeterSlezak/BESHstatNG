Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BESHStatNG.Core, BESHStatNG
Imports BESHStatNG.Excel.Common

<TestClass>
Public Class ViolinConnections49SpecTests
    Private Shared Function Sample() As ViolinPlotResult
        Return ViolinPlotCore.Compute({1, 3, 10, 12, 14, -4, 0}, {"Z", "Z", "A", "A", "A", "M", "M"})
    End Function

    Private Shared Function Json(spec As ViolinConnectionSpec) As String
        Using stream As New MemoryStream()
            Dim serializer As New DataContractJsonSerializer(GetType(ViolinConnectionSpec))
            serializer.WriteObject(stream, spec)
            Return Encoding.UTF8.GetString(stream.ToArray())
        End Using
    End Function

    <DataTestMethod><DataRow(0)><DataRow(1)><DataRow(2)><DataRow(3)><DataRow(4)><DataRow(5)><DataRow(6)><DataRow(7)>
    Public Sub AllEightSelectionsAreIndependentStableAndRoundTrip(mask As Integer)
        For Each culture In {CultureInfo.InvariantCulture, CultureInfo.GetCultureInfo("sk-SK")}
            Dim old = CultureInfo.CurrentCulture
            Try
                CultureInfo.CurrentCulture = culture
                Dim r = Sample(), d As New ViolinPlotDomainData(r, -2, 11)
                Dim options As New ViolinConnectionOptions With {
                    .ConnectMeans = (mask And 1) <> 0, .ConnectMinima = (mask And 2) <> 0, .ConnectMaxima = (mask And 4) <> 0}
                Dim spec As New ViolinConnectionSpec(r, d, options)
                Dim names = {"Group means", "Group minima", "Group maxima"}
                Dim roles = {"mean", "minimum", "maximum"}
                Dim values = New Double()() {New Double() {2, 12, -2}, New Double() {1, 10, -4}, New Double() {3, 14, 0}}
                CollectionAssert.AreEqual(roles.Where(Function(role, i) (mask And (1 << i)) <> 0).ToArray(), spec.Series.Select(Function(s) s.Role).ToArray())
                For Each series In spec.Series
                    Dim index = Array.IndexOf(roles, series.Role)
                    Assert.AreEqual(names(index), series.Name)
                    CollectionAssert.AreEqual({1.0, 2.0, 3.0}, series.Points.Select(Function(p) p.X).ToArray())
                    CollectionAssert.AreEqual(values(index), series.Points.Select(Function(p) p.Y.Value).ToArray())
                    CollectionAssert.AreEqual({"Z", "A", "M"}, series.Points.Select(Function(p) p.GroupName).ToArray())
                    CollectionAssert.AreEqual({True, False, False}, series.Points.Select(Function(p) p.StartsSegment).ToArray())
                    CollectionAssert.AreEqual({2, 3, 4}, series.Points(1).SourceObservationOrdinals)
                Next
                Dim serialized = Json(spec)
                Using stream As New MemoryStream(Encoding.UTF8.GetBytes(serialized))
                    Dim recovered = DirectCast(New DataContractJsonSerializer(GetType(ViolinConnectionSpec)).ReadObject(stream), ViolinConnectionSpec)
                    Assert.AreEqual(serialized, Json(recovered))
                    For Each series In recovered.Series
                        For Each edge In series.VisibleEdges(-2, 11)
                            Assert.IsTrue(edge.Y.All(Function(y) y >= -2 AndAlso y <= 11))
                        Next
                    Next
                End Using
                options.ConnectMeans = Not options.ConnectMeans
                Assert.AreEqual(serialized, Json(spec), "Options must not remain aliased.")
                Dim returnedSeries = spec.Series
                If returnedSeries.Length > 0 Then
                    Dim points = returnedSeries(0).Points, rows = points(0).SourceObservationOrdinals
                    rows(0) = -1 : points(0) = Nothing : returnedSeries(0) = Nothing
                    Assert.AreEqual(serialized, Json(spec), "All returned arrays are defensive copies.")
                End If
                Assert.AreEqual(serialized, Json(New ViolinConnectionSpec(r, d, New ViolinConnectionOptions With {
                    .ConnectMeans = (mask And 1) <> 0, .ConnectMinima = (mask And 2) <> 0, .ConnectMaxima = (mask And 4) <> 0})))
            Finally
                CultureInfo.CurrentCulture = old
            End Try
        Next
    End Sub

    <TestMethod>
    Public Sub DefaultsAndCanonicalAllOnSnapshot()
        Dim r = Sample(), d As New ViolinPlotDomainData(r)
        Assert.AreEqual("{""version"":1,""series"":[]}", Json(New ViolinConnectionSpec(r, d)))
        Dim spec As New ViolinConnectionSpec(r, d, New ViolinConnectionOptions With {.ConnectMeans = True, .ConnectMinima = True, .ConnectMaxima = True})
        Dim expected = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "TestData", "Violin49", "all-on.json")).Trim()
        Assert.AreEqual(expected, Json(spec))
        Assert.IsFalse(GetType(ViolinConnectionSpec).Assembly.GetReferencedAssemblies().Any(Function(a) a.Name.Contains("Interop") OrElse a.Name.Contains("Windows.Forms")))
    End Sub

    <TestMethod>
    Public Sub SingleGroupAndUnavailableStatisticsNeverCreateConnectingEdges()
        Dim options As New ViolinConnectionOptions With {.ConnectMeans = True, .ConnectMinima = True, .ConnectMaxima = True}
        Dim one = ViolinPlotCore.Compute({5}, {"single"})
        Dim spec As New ViolinConnectionSpec(one, New ViolinPlotDomainData(one), options)
        Assert.AreEqual(3, spec.Series.Length)
        Assert.IsTrue(spec.Series.All(Function(s) s.Points.Length = 1 AndAlso s.VisibleEdges(0, 10).Length = 0))
        Dim r = ViolinPlotCore.Compute({1, 3, 1.0E308, 1.0E308, 10, 12}, {"a", "a", "b", "b", "c", "c"},
            New ViolinPlotOptions With {.BandwidthRule = ViolinBandwidthRule.Manual, .ManualBandwidth = 1.0E294, .GridPoints = 32})
        spec = New ViolinConnectionSpec(r, New ViolinPlotDomainData(r, 0, 20), options)
        Assert.AreEqual(0, spec.Series(0).VisibleEdges(0, 20).Length)
        StringAssert.Contains(Json(spec), """y"":null,""startsSegment"":true")
        Using stream As New MemoryStream(Encoding.UTF8.GetBytes(Json(spec)))
            Dim copy = DirectCast(New DataContractJsonSerializer(GetType(ViolinConnectionSpec)).ReadObject(stream), ViolinConnectionSpec)
            Assert.AreEqual(0, copy.Series(0).VisibleEdges(0, 20).Length)
            Assert.IsFalse(copy.Series(0).Points(1).Y.HasValue)
        End Using
    End Sub
End Class
