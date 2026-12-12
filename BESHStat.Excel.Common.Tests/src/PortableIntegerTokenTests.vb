Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.ExceptionServices
Imports System.Runtime.Serialization
Imports System.Runtime.Serialization.Json
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.RegularExpressions
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

#If BESHSTAT_WINDOWS_PARALLEL_POLICY Then
<TestClass>
Public Class PortableIntegerTokenTests
#Else
<TestClass> <DoNotParallelize>
Public Class PortableIntegerTokenTests
#End If
    Private Shared ReadOnly Readers As New HashSet(Of String)(StringComparer.Ordinal) From {
        "ReadDocument", "ReadPlot", "ReadMcp", "ReadDetrendedNormalPlot", "ReadKolmogorovSmirnovPlot",
        "ReadGrubbs", "ReadCochranPlot", "ReadHistogram", "ReadCategoricalHistogram", "ReadKaplanMeier",
        "ReadSpcPanel", "ReadIntervals", "ReadCorrespondence", "ReadComponents", "ReadViolinConnections",
        "ReadPairedDifferences", "ReadFriedmanPlot", "ReadMetrics"}

    Private Shared Function Corpus() As IntegerCase()
        Dim path = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "IntegerTokens", "cases.json")
        Using stream = File.OpenRead(path)
            Return DirectCast(New DataContractJsonSerializer(GetType(IntegerCase())).ReadObject(stream), IntegerCase())
        End Using
    End Function

    Public Shared Iterator Function RawCases() As IEnumerable(Of Object())
        For Each item In Corpus()
            Yield New Object() {item.Id}
        Next
    End Function

    Private Shared Function Fixture(name As String) As String
        Assert.AreEqual(Path.GetFileName(name), name)
        Return File.ReadAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TestData", "TypedOutput", name))
    End Function

    Private Shared Function Splice(json As String, item As IntegerCase) As String
        Assert.IsTrue(item.Offset >= 0 AndAlso item.Offset <= json.Length - item.Find.Length, item.Id)
        Assert.AreEqual(item.Find, json.Substring(item.Offset, item.Find.Length), "Raw mutation preimage: " & item.Id)
        Return json.Substring(0, item.Offset) & item.Replacement & json.Substring(item.Offset + item.Find.Length)
    End Function

    Private Shared Function Mutate(json As String, item As IntegerCase) As String
        If item.Operation = "splice" Then Return Splice(json, item)
        Assert.AreEqual("nested-grubbs", item.Operation, item.Id)
        Dim match = Regex.Match(json, """plotJson"":""([^""]*)""", RegexOptions.CultureInvariant)
        Assert.IsTrue(match.Success, item.Id)
        Dim encoded = match.Groups(1)
        Dim nested = Encoding.Unicode.GetString(Convert.FromBase64String(encoded.Value))
        Dim replacement = Convert.ToBase64String(Encoding.Unicode.GetBytes(Splice(nested, item)))
        Return json.Substring(0, encoded.Index) & replacement & json.Substring(encoded.Index + encoded.Length)
    End Function

    Private Shared Function Invoke(name As String, argument As Object) As Object
        Try
            Return GetType(PortableOutputCodec).GetMethod(name, BindingFlags.Public Or BindingFlags.Static).Invoke(Nothing, New Object() {argument})
        Catch ex As TargetInvocationException When ex.InnerException IsNot Nothing
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw()
            Throw New InvalidOperationException("Unreachable.")
        End Try
    End Function

    <DataTestMethod> <DynamicData(NameOf(RawCases), DynamicDataSourceType.Method)>
    Public Sub RawStructuralIntegerCasesHaveExactManagedAcceptanceAndStoredSemantics(id As String)
        Dim item = Corpus().Single(Function(c) c.Id = id)
        Assert.IsTrue(Readers.Contains(item.ReaderMethod), item.Id)
        Dim original = Fixture(item.FixtureName), mutated = Mutate(original, item)
        If item.Find <> item.Replacement Then Assert.AreNotEqual(original, mutated, "Raw mutation must change the admitted JSON: " & item.Id)
        If Not item.ExpectedAccepted Then
            Assert.ThrowsException(Of FormatException)(Sub() Invoke(item.ReaderMethod, mutated), item.Id & ": " & item.Reason)
            Return
        End If
        Dim decoded = Invoke(item.ReaderMethod, mutated)
        Dim writer = "Write" & item.ReaderMethod.Substring(4)
        Dim rewritten = DirectCast(Invoke(writer, decoded), String)
        Dim expected = If(item.ExpectedRewrite = "fixture", original, mutated)
        Assert.AreEqual(expected, rewritten, "Stored values and canonical rewrite: " & item.Id)
        Assert.AreEqual(rewritten, DirectCast(Invoke(writer, decoded), String), "Same-object deterministic emission: " & item.Id)
        Assert.AreEqual(rewritten, DirectCast(Invoke(writer, Invoke(item.ReaderMethod, rewritten)), String), item.Id)
        If item.Path IsNot Nothing AndAlso item.Path.Contains("pvalueColumns") Then
            Dim table = DirectCast(DirectCast(decoded, OutputDocument).Artifacts(0), OutputTableArtifact).Model
            Dim boundary = Regex.Match(item.Replacement, """pvalueColumns"":\[(-?[0-9]+)", RegexOptions.CultureInvariant)
            Assert.IsTrue(boundary.Success, item.Id)
            Assert.AreEqual(Integer.Parse(boundary.Groups(1).Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture), table.PvalueColumns(0), item.Id)
        End If
        Using digest = SHA256.Create()
            Console.WriteLine("INTEGER_TOKEN_ACCEPT {0} {1} {2}", item.Id, item.Schema, BitConverter.ToString(digest.ComputeHash(Encoding.UTF8.GetBytes(rewritten))).Replace("-", "").ToLowerInvariant())
        End Using
    End Sub

    <TestMethod>
    Public Sub CorpusCoversEverySupportedEnvelopeAndCanonicalWriterPolicy()
        Dim cases = Corpus()
        Assert.IsTrue(cases.Length >= 300)
        Assert.AreEqual(cases.Length, cases.Select(Function(c) c.Id).Distinct(StringComparer.Ordinal).Count())
        Assert.AreEqual(18, cases.Select(Function(c) c.Schema).Distinct(StringComparer.Ordinal).Count())
        CollectionAssert.AreEquivalent(Readers.ToArray(), cases.Select(Function(c) c.ReaderMethod).Distinct(StringComparer.Ordinal).ToArray())
        Assert.IsTrue(cases.Any(Function(c) c.Operation = "nested-grubbs"))
        Assert.IsTrue(cases.Any(Function(c) c.ExpectedAccepted AndAlso c.ExpectedRewrite = "fixture" AndAlso c.Reason.Contains("unknown")))
    End Sub

    <DataTestMethod> <DataRow("en-US")> <DataRow("sk-SK")> <DataRow("de-DE")>
    Public Sub StructuralIntegerPolicyIsCultureIndependent(culture As String)
        Dim prior = CultureInfo.CurrentCulture, priorUi = CultureInfo.CurrentUICulture
        Try
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture)
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo(culture)
            For Each item In Corpus()
                Dim mutated = Mutate(Fixture(item.FixtureName), item)
                If item.ExpectedAccepted Then
                    Assert.IsNotNull(Invoke(item.ReaderMethod, mutated), item.Id)
                Else
                    Assert.ThrowsException(Of FormatException)(Sub() Invoke(item.ReaderMethod, mutated), item.Id)
                End If
            Next
        Finally
            CultureInfo.CurrentCulture = prior : CultureInfo.CurrentUICulture = priorUi
        End Try
    End Sub

    <DataContract>
    Private NotInheritable Class IntegerCase
        <DataMember(Name:="id")> Public Property Id As String
        <DataMember(Name:="fixture")> Public Property FixtureName As String
        <DataMember(Name:="schema")> Public Property Schema As String
        <DataMember(Name:="readerMethod")> Public Property ReaderMethod As String
        <DataMember(Name:="operation")> Public Property Operation As String
        <DataMember(Name:="offset")> Public Property Offset As Integer
        <DataMember(Name:="find")> Public Property Find As String
        <DataMember(Name:="replace")> Public Property Replacement As String
        <DataMember(Name:="expectedAccepted")> Public Property ExpectedAccepted As Boolean
        <DataMember(Name:="expectedRewrite")> Public Property ExpectedRewrite As String
        <DataMember(Name:="path")> Public Property Path As String
        <DataMember(Name:="reason")> Public Property Reason As String
    End Class
End Class
