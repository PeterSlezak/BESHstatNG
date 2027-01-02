Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Xml.Linq
Imports ExcelDna.Integration
Imports Microsoft.VisualStudio.TestTools.UnitTesting

'Prospective active registration contract copied from authenticated corrected82
'descriptors. The historical descriptor receipt remains immutable and separate.
Friend NotInheritable Class AuthorizedWindowsWorksheetContracts
    Private Sub New()
    End Sub

    Private Shared Function RepositoryRoot() As String
        Dim configured = Environment.GetEnvironmentVariable("BESHSTAT_04A02_SOURCE_ROOT")
        If Not String.IsNullOrEmpty(configured) Then Return configured
        Dim folder As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While folder IsNot Nothing AndAlso Not File.Exists(Path.Combine(folder.FullName, "AGENTS.md"))
            folder = folder.Parent
        End While
        Assert.IsNotNull(folder, "Repository source root is required.")
        Return folder.FullName
    End Function

    Public Shared Sub AssertRegistration(host As Assembly)
        Dim expected = XElement.Load(Path.Combine(RepositoryRoot(), "BESHStatNG.Test/TestData/UdfRegistration/authorized-windows-worksheet-contracts.xml"))
        Assert.AreEqual("274", expected.Attribute("count").Value)
        Dim expectedRows = expected.Elements("export").ToDictionary(Function(e) e.Attribute("name").Value, StringComparer.Ordinal)
        Assert.AreEqual(274, expectedRows.Count)
        Dim extensions As New HashSet(Of String)(NcaFormulaWindowsTests.ExportNames(), StringComparer.Ordinal)
        Dim actual As New Collections.Generic.Dictionary(Of String, XElement)(StringComparer.OrdinalIgnoreCase)
        Dim methods As New Dictionary(Of String, MethodInfo)(StringComparer.Ordinal)
        Dim orderAudit As New List(Of XElement)
        Dim flags = BindingFlags.Public Or BindingFlags.NonPublic Or BindingFlags.Static Or BindingFlags.Instance Or BindingFlags.DeclaredOnly
        For Each owner In host.GetTypes()
            For Each method In owner.GetMethods(flags)
                Dim registration = method.GetCustomAttribute(Of ExcelFunctionAttribute)()
                If registration Is Nothing Then Continue For
                Assert.IsTrue(registration.Name.StartsWith("BESH.", StringComparison.Ordinal))
                If extensions.Remove(registration.Name) Then
                    Assert.AreEqual(GetType(WorksheetFunctions.NcaWorksheetUdfs), owner, registration.Name)
                    Continue For
                End If
                Assert.IsFalse(actual.ContainsKey(registration.Name), "Duplicate export: " & registration.Name)
                actual.Add(registration.Name, Descriptor(method, registration.Name))
                methods.Add(registration.Name, method)
            Next
        Next
        Assert.AreEqual(0, extensions.Count, "All authorized NCA extensions must be exported.")
        CollectionAssert.AreEquivalent(expectedRows.Keys.ToArray(), actual.Keys.ToArray())
        AssertAttributeComparisonRejectsContractChanges(methods.Values.First())
        For Each entry In expectedRows
            'The fixed historical fixture stays byte-identical. Only named-argument
            'ordering is normalized in this detached comparison copy, after every
            'historical token matches one exact typed current metadata argument.
            Dim compared = New XElement(entry.Value), method = methods(entry.Key)
            NormalizeHistoricalAttributes(compared.Element("attributes"), method.GetCustomAttributesData(), entry.Key & "|method", orderAudit)
            Dim parameters = compared.Element("parameters").Elements("parameter").ToArray(), currentParameters = method.GetParameters()
            Assert.AreEqual(parameters.Length, currentParameters.Length, entry.Key)
            For i As Integer = 0 To parameters.Length - 1
                NormalizeHistoricalAttributes(parameters(i).Element("attributes"), currentParameters(i).GetCustomAttributesData(),
                                              entry.Key & "|parameter:" & i.ToString(CultureInfo.InvariantCulture), orderAudit)
            Next
            Assert.AreEqual(compared.ToString(SaveOptions.DisableFormatting), actual(entry.Key).ToString(SaveOptions.DisableFormatting),
                            "Authorized registration contract for {0}", entry.Key)
        Next
        Console.WriteLine(New XElement("registrationAttributeOrderAudit", New XAttribute("normalization", "NamedArgumentOrderOnly"),
                                      New XAttribute("reordered", orderAudit.Count), orderAudit).ToString(SaveOptions.DisableFormatting))
        Dim dna As String
        Using hash = SHA256.Create()
            dna = BitConverter.ToString(hash.ComputeHash(File.ReadAllBytes(Path.Combine(RepositoryRoot(), "BESHstatNG/BESHStatNG-AddIn.dna")))).Replace("-", "").ToLowerInvariant()
        End Using
        Assert.AreEqual("7e53973f8acc7df57595cc1290dc67ab1423997676ebb0f686a0f38a9b92b28e", dna)
        Assert.AreEqual(dna, expected.Attribute("dnaSha256").Value)
    End Sub

    Private Shared Function Attributes(member As IEnumerable(Of CustomAttributeData)) As XElement
        Return New XElement("attributes", member.Select(Function(a) TypedAttribute(a)).
                            OrderBy(Function(a) a.ToString(SaveOptions.DisableFormatting), StringComparer.Ordinal))
    End Function

    Private Shared Sub ValidateKnownAttribute(data As CustomAttributeData)
        'These are the three exact attribute types in the authenticated descriptor
        'fixture. Their installed Excel-DNA 1.9/net48 contracts use public empty
        'constructors and named public fields, with the following fixed field types.
        Assert.IsTrue(data.Constructor.IsPublic AndAlso Not data.Constructor.IsStatic)
        Assert.AreEqual(data.AttributeType, data.Constructor.DeclaringType)
        Assert.AreEqual(0, data.Constructor.GetParameters().Length)
        Assert.AreEqual(0, data.ConstructorArguments.Count)
        Dim fields As New Dictionary(Of String, Type)(StringComparer.Ordinal)
        Select Case data.AttributeType.FullName
            Case "ExcelDna.Integration.ExcelFunctionAttribute"
                For Each name In New String() {"Category", "Name", "Description", "HelpTopic"}
                    fields.Add(name, GetType(String))
                Next
                For Each name In New String() {"IsVolatile", "IsHidden", "IsExceptionSafe", "IsMacroType", "IsThreadSafe", "IsClusterSafe", "ExplicitRegistration", "SuppressOverwriteError"}
                    fields.Add(name, GetType(Boolean))
                Next
            Case "ExcelDna.Integration.ExcelArgumentAttribute"
                fields.Add("AllowReference", GetType(Boolean))
                fields.Add("Name", GetType(String)) : fields.Add("Description", GetType(String))
            Case "System.Runtime.InteropServices.OptionalAttribute"
            Case Else
                Assert.Fail("Unrecognized registration attribute contract: " & data.AttributeType.FullName)
        End Select
        Assert.AreEqual(data.NamedArguments.Count, data.NamedArguments.Select(Function(a) a.MemberName).Distinct(StringComparer.Ordinal).Count())
        For Each argument In data.NamedArguments
            Assert.IsTrue(fields.ContainsKey(argument.MemberName), argument.MemberName)
            Assert.IsTrue(argument.IsField, argument.MemberName)
            Assert.AreEqual(data.AttributeType, argument.MemberInfo.DeclaringType)
            Assert.AreEqual(fields(argument.MemberName), DirectCast(argument.MemberInfo, FieldInfo).FieldType)
            Assert.AreEqual(fields(argument.MemberName), argument.TypedValue.ArgumentType)
            If argument.TypedValue.Value IsNot Nothing Then Assert.AreEqual(fields(argument.MemberName), argument.TypedValue.Value.GetType())
        Next
    End Sub

    Private Shared Function TypedAttribute(data As CustomAttributeData) As XElement
        ValidateKnownAttribute(data)
        Return New XElement("attribute", New XAttribute("type", data.AttributeType.FullName),
                            New XElement("constructor", New XAttribute("public", True), New XAttribute("static", False), New XAttribute("parameterCount", 0)),
                            data.NamedArguments.OrderBy(Function(a) a.MemberName, StringComparer.Ordinal).
                            Select(Function(a) New XElement("named", New XAttribute("name", a.MemberName), New XAttribute("kind", "field"),
                                                           New XAttribute("type", a.TypedValue.ArgumentType.FullName),
                                                           New XElement("exactRepresentation", a.TypedValue.ToString()))))
    End Function

    Private Shared Function HistoricalAttribute(raw As String, data As CustomAttributeData, context As String, audit As List(Of XElement)) As XElement
        ValidateKnownAttribute(data)
        Dim prefix = "[" & data.AttributeType.FullName & "("
        Assert.IsTrue(raw.StartsWith(prefix, StringComparison.Ordinal) AndAlso raw.EndsWith(")]", StringComparison.Ordinal), context)
        Dim remaining = data.NamedArguments.Select(Function(a) a.ToString()).ToList()
        Dim payload = raw.Substring(prefix.Length, raw.Length - prefix.Length - 2)
        Dim observedOrder As New List(Of String)
        While payload.Length > 0
            'Match complete typed metadata tokens rather than splitting at commas:
            'string values can contain commas, equals signs and embedded quotes.
            Dim matches = remaining.Where(Function(token) payload.StartsWith(token, StringComparison.Ordinal) AndAlso
                                               (payload.Length = token.Length OrElse payload.Substring(token.Length).StartsWith(", ", StringComparison.Ordinal))).ToArray()
            Assert.AreEqual(1, matches.Length, "Historical registration token must match exactly: {0}", context)
            Dim matched = matches(0)
            observedOrder.Add(data.NamedArguments.Single(Function(a) String.Equals(a.ToString(), matched, StringComparison.Ordinal)).MemberName)
            remaining.Remove(matched)
            payload = payload.Substring(matched.Length)
            If payload.Length > 0 Then payload = payload.Substring(2)
        End While
        Assert.AreEqual(0, remaining.Count, "Missing historical registration argument: {0}", context)
        Dim normalized = TypedAttribute(data)
        Dim currentRaw = data.ToString()
        If Not String.Equals(raw, currentRaw, StringComparison.Ordinal) Then
            audit.Add(New XElement("attribute", New XAttribute("context", context), New XAttribute("type", data.AttributeType.FullName),
                                   New XAttribute("historicalOrder", String.Join(",", observedOrder)),
                                   New XAttribute("currentOrder", String.Join(",", data.NamedArguments.Select(Function(a) a.MemberName))),
                                   New XAttribute("historicalRawSha256", TextHash(raw)), New XAttribute("currentRawSha256", TextHash(currentRaw)),
                                   New XAttribute("typedCanonicalSha256", TextHash(normalized.ToString(SaveOptions.DisableFormatting)))))
        End If
        Return normalized
    End Function

    Private Shared Sub NormalizeHistoricalAttributes(expected As XElement, metadata As IEnumerable(Of CustomAttributeData), context As String, audit As List(Of XElement))
        Dim unused = metadata.ToList(), normalized As New List(Of XElement)
        Assert.AreEqual(expected.Elements("attribute").Count(), unused.Count, "Attribute multiplicity: {0}", context)
        For Each old In expected.Elements("attribute")
            Dim matches = unused.Where(Function(a) old.Value.StartsWith("[" & a.AttributeType.FullName & "(", StringComparison.Ordinal)).ToArray()
            Assert.AreEqual(1, matches.Length, "Exact attribute type and multiplicity: {0}", context)
            normalized.Add(HistoricalAttribute(old.Value, matches(0), context, audit))
            unused.Remove(matches(0))
        Next
        Assert.AreEqual(0, unused.Count, context)
        expected.ReplaceNodes(normalized.OrderBy(Function(a) a.ToString(SaveOptions.DisableFormatting), StringComparer.Ordinal))
    End Sub

    Private Shared Function TextHash(value As String) As String
        Using hash = SHA256.Create()
            Return BitConverter.ToString(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(value))).Replace("-", "").ToLowerInvariant()
        End Using
    End Function

    Private Shared Sub AssertAttributeComparisonRejectsContractChanges(method As MethodInfo)
        Dim data = method.GetCustomAttributesData().Single(Function(a) a.AttributeType Is GetType(ExcelFunctionAttribute))
        Dim prefix = "[" & data.AttributeType.FullName & "(", tokens = data.NamedArguments.Select(Function(a) a.ToString()).ToArray()
        Dim expected = TypedAttribute(data).ToString(SaveOptions.DisableFormatting)
        Dim reversed = prefix & String.Join(", ", tokens.Reverse()) & ")]"
        Assert.AreEqual(expected, HistoricalAttribute(reversed, data, "order-positive-control", New List(Of XElement)).ToString(SaveOptions.DisableFormatting))
        Dim wrong As New List(Of String) From {
            prefix & "1, " & String.Join(", ", tokens) & ")]",
            prefix & String.Join(", ", tokens.Skip(1)) & ")]",
            prefix & String.Join(", ", tokens.Concat(New String() {tokens(0)})) & ")]",
            prefix & String.Join(", ", tokens.Concat(New String() {"Unapproved = True"})) & ")]",
            reversed.Replace(data.AttributeType.FullName, "System.ObsoleteAttribute")}
        Dim name = data.NamedArguments.Single(Function(a) a.MemberName = "Name").ToString()
        wrong.Add(reversed.Replace(name, "Name = True"))
        wrong.Add(reversed.Replace(name, "Name = ""BESH.WRONG"""))
        For Each changed In wrong
            Assert.ThrowsException(Of AssertFailedException)(Sub() HistoricalAttribute(changed, data, "negative-contract-control", New List(Of XElement)))
        Next
        Dim duplicate As New XElement("attributes", New XElement("attribute", reversed), New XElement("attribute", reversed))
        Assert.ThrowsException(Of AssertFailedException)(Sub() NormalizeHistoricalAttributes(duplicate, New CustomAttributeData() {data}, "negative-attribute-multiplicity", New List(Of XElement)))
    End Sub

    Private Shared Function Descriptor(method As MethodInfo, exportName As String) As XElement
        Return New XElement("export", New XAttribute("name", exportName), New XAttribute("owner", method.DeclaringType.FullName),
                            New XAttribute("method", method.Name), New XAttribute("returnType", method.ReturnType.FullName),
                            New XAttribute("static", method.IsStatic), New XAttribute("public", method.IsPublic),
                            Attributes(method.GetCustomAttributesData()),
                            New XElement("parameters", method.GetParameters().Select(Function(p) Parameter(p))))
    End Function

    Private Shared Function Parameter(value As ParameterInfo) As XElement
        Dim defaultText = "none"
        If value.HasDefaultValue Then
            defaultText = If(value.DefaultValue Is Nothing, "null", value.DefaultValue.GetType().FullName & ":" & Convert.ToString(value.DefaultValue, CultureInfo.InvariantCulture))
        End If
        Return New XElement("parameter", New XAttribute("position", value.Position), New XAttribute("name", value.Name),
                            New XAttribute("type", value.ParameterType.FullName), New XAttribute("optional", value.IsOptional),
                            New XAttribute("default", defaultText), Attributes(value.GetCustomAttributesData()))
    End Function
End Class
