Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.IO
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Text
Imports System.Xml
Imports System.Xml.Serialization
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableWireIdentityTests
    <TestMethod>
    Public Sub PortableContractsRetainExistingSchemaNamesAndNamespaces()
        Dim commonTypes As Type() = {GetType(ViolinConnectionPoint), GetType(ViolinConnectionSeries), GetType(ViolinConnectionSpec),
                                    GetType(FriedmanRankPoint), GetType(FriedmanRankGroup), GetType(FriedmanPlotSpec),
                                    GetType(AnalysisResultDocumentSnapshot), GetType(AnalysisTableSnapshot), GetType(AnalysisMetricSnapshot),
                                    GetType(AnalysisIssueSnapshot), GetType(AnalysisCellAddressSnapshot), GetType(AnalysisDocumentStatus), GetType(AnalysisMetricRole),
                                    GetType(SpreadsheetCellKind), GetType(SpreadsheetDateSystem), GetType(SpreadsheetAddressDialect)}
        For Each kind In commonTypes
            Dim wireName = kind.Name
            If kind Is GetType(FriedmanRankPoint) Then wireName = "FriedmanRankPoint52"
            If kind Is GetType(FriedmanRankGroup) Then wireName = "FriedmanRankGroup52"
            If kind Is GetType(FriedmanPlotSpec) Then wireName = "FriedmanPlotSpec52"
            Dim exporter As New XsdDataContractExporter()
            Dim schema = exporter.GetSchemaTypeName(kind), root = exporter.GetRootElementName(kind)
            Assert.AreEqual(wireName, schema.Name)
            Assert.AreEqual("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon", schema.Namespace)
            Assert.AreEqual(wireName, root.Name)
            Assert.AreEqual(schema.Namespace, root.Namespace)
            Assert.AreEqual("BESHStatNG.Excel.Common", kind.Namespace)
        Next
        Dim statusExporter As New XsdDataContractExporter()
        Dim statusSchema = statusExporter.GetSchemaTypeName(GetType(FriedmanNemenyiStatus))
        Assert.AreEqual("FriedmanNemenyiStatus", statusSchema.Name)
        Assert.AreEqual("http://schemas.datacontract.org/2004/07/BESHStatNG.nonparametric", statusSchema.Namespace)
    End Sub

    <TestMethod>
    Public Sub ExistingPolymorphicJsonDiscriminatorRemainsReadableAndWritable()
        Const payload As String = "{""__type"":""ViolinConnectionSpec:#BESHStatNG.ExcelCommon"",""version"":1,""series"":[]}"
        Dim serializer As New DataContractJsonSerializer(GetType(Object), New Type() {GetType(ViolinConnectionSpec), GetType(ViolinConnectionSeries), GetType(ViolinConnectionPoint)})
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(payload))
            Dim restored = DirectCast(serializer.ReadObject(input), ViolinConnectionSpec)
            Assert.AreEqual(1, restored.Version)
            Assert.AreEqual(0, restored.Series.Length)
            Using output As New MemoryStream()
                serializer.WriteObject(output, restored)
                Assert.AreEqual(payload, Encoding.UTF8.GetString(output.ToArray()))
            End Using
        End Using
    End Sub

    <TestMethod>
    Public Sub ExistingNestedFriedmanXmlPayloadRemainsReadable()
        Const payload As String = "<FriedmanRankPoint52 xmlns=""http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon""><caption>A [1]</caption><id>1</id><normalized>0</normalized><rank>1</rank><sum>8</sum></FriedmanRankPoint52>"
        Dim serializer As New DataContractSerializer(GetType(FriedmanRankPoint))
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(payload))
            Dim restored = DirectCast(serializer.ReadObject(input), FriedmanRankPoint)
            Assert.AreEqual(1, restored.Ordinal)
            Assert.AreEqual("A [1]", restored.Label)
            Assert.AreEqual(1.0R, restored.MeanRank)
            Assert.AreEqual(8.0R, restored.SumRank)
            Assert.AreEqual(0.0R, restored.NormalizedX)
        End Using
    End Sub

    <TestMethod>
    Public Sub ExistingEnumLabelsAndValuesRetainTheirWireContract()
        Dim contracts As New System.Collections.Generic.Dictionary(Of Type, String()) From {
            {GetType(AnalysisDocumentStatus), New String() {"Succeeded", "Failed"}},
            {GetType(AnalysisMetricRole), New String() {"Statistic", "PValue"}},
            {GetType(FriedmanNemenyiStatus), New String() {"Available", "RanksUnavailable", "InsufficientBlocks", "InsufficientTreatments", "InvalidTreatmentIdentities", "UnsupportedTreatmentCount", "NumericalFailure", "WorkLimit"}},
            {GetType(SpreadsheetAddressDialect), New String() {"Unknown", "ExcelA1", "HostNative"}},
            {GetType(SpreadsheetCellKind), New String() {"Blank", "Number", "Text", "Bool", "CellError"}},
            {GetType(SpreadsheetDateSystem), New String() {"Unknown", "Excel1900", "Excel1904"}}}
        For Each contract In contracts
            Dim kind = contract.Key
            CollectionAssert.AreEqual(contract.Value, [Enum].GetNames(kind))
            Assert.AreEqual(GetType(Integer), [Enum].GetUnderlyingType(kind))
            Assert.IsFalse(kind.IsDefined(GetType(FlagsAttribute), False))
            Dim values = [Enum].GetValues(kind)
            For index As Integer = 0 To values.Length - 1
                Assert.AreEqual(index, Convert.ToInt32(values.GetValue(index)))
                Dim serializer As New DataContractSerializer(kind)
                Using stream As New MemoryStream()
                    serializer.WriteObject(stream, values.GetValue(index))
                    stream.Position = 0
                    Assert.AreEqual(values.GetValue(index), serializer.ReadObject(stream))
                End Using
            Next
            For Each number In New Integer() {-1, 1024}
                Dim value = [Enum].ToObject(kind, number)
                Using stream As New MemoryStream()
                    Dim serializer As New DataContractSerializer(kind)
                    Assert.ThrowsException(Of SerializationException)(Sub() serializer.WriteObject(stream, value))
                End Using
                Using stream As New MemoryStream()
                    Dim serializer As New DataContractJsonSerializer(kind)
                    serializer.WriteObject(stream, value)
                    Assert.AreEqual(number.ToString(System.Globalization.CultureInfo.InvariantCulture), Encoding.UTF8.GetString(stream.ToArray()))
                End Using
            Next
        Next
    End Sub

    <TestMethod>
    Public Sub SettingsKeepUnqualifiedXmlRootAndNestedEnumValues()
        Dim settings As New BeshStatNgSettings With {.DefaultAlpha = 0.01R, .DefaultRandomSeed = 12345}
        settings.PValuePresentation.SmallValueDisplay = PValueSmallValueDisplay.ScientificNotation
        Dim serializer As New XmlSerializer(GetType(BeshStatNgSettings))
        Using stream As New MemoryStream()
            serializer.Serialize(stream, settings)
            stream.Position = 0
            Dim document As New XmlDocument()
            document.Load(stream)
            Assert.AreEqual("BeshStatNgSettings", document.DocumentElement.LocalName)
            Assert.AreEqual(String.Empty, document.DocumentElement.NamespaceURI)
            Assert.AreEqual("3", document.DocumentElement.GetAttribute("version"))
            Assert.AreEqual("ScientificNotation", document.SelectSingleNode("/BeshStatNgSettings/PValuePresentation/SmallValueDisplay").InnerText)
            stream.Position = 0
            Dim restored = DirectCast(serializer.Deserialize(stream), BeshStatNgSettings)
            Assert.AreEqual(0.01R, restored.DefaultAlpha)
            Assert.AreEqual(12345, restored.DefaultRandomSeed)
        End Using
    End Sub

    <TestMethod>
    Public Sub RegisteredDetailTypesKeepFrozenSnapshotIdentities()
        Dim grouped As New GroupedNumericData({"A", "B", "C"}, New Double()() {New Double() {1, 2, 4, 5}, New Double() {3, 4, 5, 7}, New Double() {6, 7, 8, 10}})
        Dim identifiers As String() = {AnalysisIds.OneWayAnova, AnalysisIds.KruskalWallis}
        Dim expected As String() = {"BESHStatNG.ExcelCommon.OneWayAnovaApplicationResult", "BESHStatNG.ExcelCommon.KruskalWallisApplicationResult"}
        For index As Integer = 0 To identifiers.Length - 1
            Dim result = SharedAnalysisApplicationService.Run(identifiers(index), grouped)
            Assert.AreEqual(expected(index), result.Document.TypedDetail.DetailTypeName)
            Assert.AreEqual(expected(index), result.Document.ToContractSnapshot().DetailTypeName)
            Assert.IsTrue(result.Detail.GetType().FullName.StartsWith("BESHStatNG.Excel.Common.", StringComparison.Ordinal))
        Next
    End Sub

    <TestMethod>
    Public Sub UnregisteredDetailsKeepTheirActualRuntimeTypeIdentity()
        Dim value As New Version(1, 2, 3, 4)
        Dim detail = AnalysisDetailArtifact.FromValue(value)
        Assert.AreEqual(value.GetType().FullName, detail.DetailTypeName)
        Dim restored As Version = Nothing
        Assert.IsTrue(detail.TryGet(restored))
        Assert.AreSame(value, restored)
    End Sub
End Class
