Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports Microsoft.VisualStudio.TestTools.UnitTesting

' An authored successor to named clauses in the immutable Stage304/semantic/wire
' records. All other leaves, types, key/array order, roles and decisions stay exact.
' Numerical references: independent base-R equations and positive defining-law
' normal-range/chi integral, with budgets declared before candidate comparison.
Friend NotInheritable Class AnovaProjectionAssertions
    Friend Const GamesHowellFootnote As String = "Bounded Games-Howell numerical route: direct studentized-range survival, fractional Welch DF; unavailable outside the declared numerical/work domain. No additional multiplicity correction."

    Private NotInheritable Class ProbabilityReference
        Friend Sub New(oldValue As Double, reference As Double, budget As Double)
            Me.OldValue = oldValue : Me.Reference = reference : Me.Budget = budget
        End Sub
        Friend ReadOnly OldValue As Double
        Friend ReadOnly Reference As Double
        Friend ReadOnly Budget As Double
    End Class

    Private Shared Function References(name As String, root As JsonObject, semantic As Boolean) As Dictionary(Of String, ProbabilityReference)
        Dim result As New Dictionary(Of String, ProbabilityReference)(StringComparer.Ordinal)
        If Not name.StartsWith("anova-", StringComparison.Ordinal) Then Return result
        Dim tables = DirectCast(root(If(semantic, "artifacts", "tables")), JsonArray)
        AddProbability(result, tables, semantic, 0, 1, 5, 0.006591796875R, 0.006591796875R, 2.0E-12 * 0.006591796875R + 2.0E-16)
        If name = "anova-base" Then Return result
        Dim tukey = If(name = "anova-all-posthoc", 3, 1)
        Dim oldTukey = {0.48272718037296836R, 0.006493500753989023R, 0.024228838299015898R}
        Dim newTukey = {0.482727279503119R, 0.00649372115386592R, 0.0242290534124256R}
        For row As Integer = 1 To 3
            ' Preserve StudentizedRangeIntegration.FinalRelativeBudget=1e-11;
            ' reserve 1e-14 absolute for independent reference uncertainty
            ' (largest reported quadrature error here is 7.67e-15).
            AddProbability(result, tables, semantic, tukey, row, 4, oldTukey(row - 1), newTukey(row - 1), newTukey(row - 1) * 1.0E-11 - 1.0E-14)
        Next
        If name <> "anova-all-posthoc" Then Return result
        Dim oldLsd = {0.26656970338006847R, 0.0027136820350937008R, 0.010401720935464098R}
        Dim newLsd = {0.266569703380069R, 0.0027136820350938R, 0.010401720935464R}
        Dim oldBonferroni = {0.7997091101402054R, 0.008141046105281102R, 0.031205162806392295R}
        Dim newBonferroni = {0.799709110140207R, 0.00814104610528139R, 0.0312051628063921R}
        Dim oldGh = {0.5014654057218035R, 0.017515427113387272R, 0.04545807235144328R}
        Dim newGh = {0.501468985591419R, 0.017522539892067R, 0.0454649809759956R}
        For row As Integer = 1 To 3
            AddProbability(result, tables, semantic, 1, row, 4, oldLsd(row - 1), newLsd(row - 1), 2.0E-12 * newLsd(row - 1) + 2.0E-15)
            AddProbability(result, tables, semantic, 2, row, 4, oldBonferroni(row - 1), newBonferroni(row - 1), 2.0E-12 * newBonferroni(row - 1) + 2.0E-15)
            AddProbability(result, tables, semantic, 4, row, 5, oldGh(row - 1), newGh(row - 1), 1.0E-7 * newGh(row - 1))
        Next
        Return result
    End Function

    Private Shared Sub AddProbability(target As Dictionary(Of String, ProbabilityReference), tables As JsonArray, semantic As Boolean,
                                      table As Integer, row As Integer, column As Integer, oldValue As Double, reference As Double, budget As Double)
        Dim width = tables(table)(If(semantic, "columns", "columnCount")).GetValue(Of Integer)()
        Dim path = If(semantic, "/artifacts/", "/tables/") & table.ToString(CultureInfo.InvariantCulture) & "/cells/" & (row * width + column).ToString(CultureInfo.InvariantCulture) & "/value"
        If Not semantic Then path &= "/numberValue"
        target.Add(path, New ProbabilityReference(oldValue, reference, budget))
    End Sub

    Friend Shared Function SemanticSuccessor(name As String, oldJson As String) As JsonObject
        Return Successor(name, oldJson, True)
    End Function

    Private Shared Function Successor(name As String, oldJson As String, semantic As Boolean) As JsonObject
        Dim root = DirectCast(JsonNode.Parse(oldJson), JsonObject)
        If name <> "anova-welch-tukey" AndAlso name <> "anova-all-posthoc" Then Return root
        Dim tables = DirectCast(root(If(semantic, "artifacts", "tables")), JsonArray)
        Dim tukey = If(name = "anova-all-posthoc", 3, 1)
        Dim oldCi = {"-1 (-3.5052328 to 1.5052327)", "-4 (-6.505233 to -1.4947673)", "-3 (-5.505233 to -0.49476728)"}
        Dim newCi = {"-1 (-3.5052357 to 1.5052357)", "-4 (-6.5052357 to -1.4947643)", "-3 (-5.5052357 to -0.49476433)"}
        For row As Integer = 1 To 3
            ReplaceText(tables(tukey), semantic, row, 1, oldCi(row - 1), newCi(row - 1))
        Next
        If name <> "anova-all-posthoc" Then Return root
        Dim oldGhCi = {"-1 (-3.9098556 to 1.9098556)", "-4 (-6.9098554 to -1.0901444)", "-3 (-5.9098554 to -0.09014443)"}
        Dim newGhCi = {"-1 (-3.9099846487979564 to 1.9099846487979564)", "-4 (-6.9099846487979564 to -1.0900153512020436)", "-3 (-5.9099846487979564 to -0.090015351202043625)"}
        Dim oldQ = {"1.7320508", "6.928203", "5.196152"}
        Dim newQ = {"1.7320508075688774", "6.9282032302755097", "5.1961524227066329"}
        For row As Integer = 1 To 3
            ReplaceText(tables(4), semantic, row, 1, oldGhCi(row - 1), newGhCi(row - 1))
            ReplaceText(tables(4), semantic, row, 2, "0.8164966", "0.81649658092772603")
            ReplaceText(tables(4), semantic, row, 3, oldQ(row - 1), newQ(row - 1))
        Next
        Dim gh = tables(4)
        Assert.AreEqual(5, gh(If(semantic, "rows", "rowCount")).GetValue(Of Integer)(), "Immutable old GH shape")
        gh(If(semantic, "rows", "rowCount")) = JsonValue.Create(6)
        Dim cells = DirectCast(gh("cells"), JsonArray)
        Assert.AreEqual(30, cells.Count)
        For column As Integer = 0 To 5
            ' Derive only the added footer's schema from the old footer template;
            ' its position/content/flags are authored and independent of actual output.
            Dim footer = cells(24 + column).DeepClone()
            footer("row") = JsonValue.Create(5)
            If semantic Then footer("id") = JsonValue.Create("5:" & column.ToString(CultureInfo.InvariantCulture))
            If column = 0 Then footer("value")(If(semantic, "text", "textValue")) = JsonValue.Create(GamesHowellFootnote)
            cells.Add(footer)
        Next
        If Not semantic Then
            Assert.AreEqual(33, gh("bounds")("endRow").GetValue(Of Integer)())
            gh("bounds")("endRow") = JsonValue.Create(34)
            Assert.AreEqual(33, root("usedBounds")("endRow").GetValue(Of Integer)())
            root("usedBounds")("endRow") = JsonValue.Create(34)
        End If
        Return root
    End Function

    Private Shared Sub ReplaceText(table As JsonNode, semantic As Boolean, row As Integer, column As Integer, oldText As String, newText As String)
        Dim width = table(If(semantic, "columns", "columnCount")).GetValue(Of Integer)()
        Dim value = table("cells")(row * width + column)("value")
        Dim key = If(semantic, "text", "textValue")
        Assert.AreEqual(oldText, value(key).GetValue(Of String)(), "Immutable historical CI/presentation clause")
        value(key) = JsonValue.Create(newText)
    End Sub

    Friend Shared Sub AssertSemantic(name As String, oldJson As String, actual As String)
        AssertProjection(name, oldJson, actual, True)
    End Sub

    Friend Shared Sub AssertWire(name As String, oldJson As String, actual As String)
        AssertProjection(name, oldJson, actual, False)
    End Sub

    Private Shared Sub AssertProjection(name As String, oldJson As String, actual As String, semantic As Boolean)
        Dim expected = Successor(name, oldJson, semantic)
        Dim reference = References(name, expected, semantic)
        Using before = JsonDocument.Parse(expected.ToJsonString()), after = JsonDocument.Parse(actual)
            Compare(before.RootElement, after.RootElement, "", reference, semantic)
        End Using
    End Sub

    Friend Shared Sub AssertCandidate(oldJson As String, actual As String)
        Dim p = New ProbabilityReference(0.177978515625R, 0.177978515625R, 2.0E-12 * 0.177978515625R + 2.0E-16)
        Dim reference As New Dictionary(Of String, ProbabilityReference)(StringComparer.Ordinal) From {
            {"/metrics/PValue", p}, {"/tables/0/cells/1/5/value", p}}
        Using before = JsonDocument.Parse(oldJson), after = JsonDocument.Parse(actual)
            Compare(before.RootElement, after.RootElement, "", reference, False)
        End Using
    End Sub

    Private Shared Sub Compare(expected As JsonElement, actual As JsonElement, path As String,
                               reference As Dictionary(Of String, ProbabilityReference), semantic As Boolean)
        Dim probability As ProbabilityReference = Nothing
        If reference.TryGetValue(path, probability) Then
            If semantic Then
                Assert.AreEqual(JsonValueKind.Object, actual.ValueKind, path)
                CollectionAssert.AreEqual(expected.EnumerateObject().Select(Function(p) p.Name).ToArray(), actual.EnumerateObject().Select(Function(p) p.Name).ToArray(), path)
                Assert.AreEqual("Number", actual.GetProperty("kind").GetString(), path)
                Assert.AreEqual("Binary64", actual.GetProperty("representation").GetString(), path)
                Dim oldValue = Double.Parse(expected.GetProperty("binary64").GetString(), CultureInfo.InvariantCulture)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(probability.OldValue), BitConverter.DoubleToInt64Bits(oldValue), path & " original")
                Dim value = Double.Parse(actual.GetProperty("binary64").GetString(), CultureInfo.InvariantCulture)
                Assert.AreEqual(value.ToString("R", CultureInfo.InvariantCulture), actual.GetProperty("binary64").GetString(), path & " round-trip")
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture), actual.GetProperty("bits").GetString(), path & " exact current numeric bits")
                Assert.AreEqual(probability.Reference, value, probability.Budget, path & " independent law")
            Else
                Assert.AreEqual(JsonValueKind.Number, expected.ValueKind, path)
                Assert.AreEqual(JsonValueKind.Number, actual.ValueKind, path)
                Assert.AreEqual(BitConverter.DoubleToInt64Bits(probability.OldValue), BitConverter.DoubleToInt64Bits(expected.GetDouble()), path & " original")
                Assert.AreEqual(probability.Reference, actual.GetDouble(), probability.Budget, path & " independent law")
            End If
            Return
        End If
        Assert.AreEqual(expected.ValueKind, actual.ValueKind, path)
        Select Case expected.ValueKind
            Case JsonValueKind.Object
                Dim a = expected.EnumerateObject().ToArray(), b = actual.EnumerateObject().ToArray()
                CollectionAssert.AreEqual(a.Select(Function(p) p.Name).ToArray(), b.Select(Function(p) p.Name).ToArray(), path)
                For i As Integer = 0 To a.Length - 1
                    Compare(a(i).Value, b(i).Value, path & "/" & a(i).Name, reference, semantic)
                Next
            Case JsonValueKind.Array
                Assert.AreEqual(expected.GetArrayLength(), actual.GetArrayLength(), path)
                For i As Integer = 0 To expected.GetArrayLength() - 1
                    Compare(expected(i), actual(i), path & "/" & i.ToString(CultureInfo.InvariantCulture), reference, semantic)
                Next
            Case JsonValueKind.String
                Assert.AreEqual(expected.GetString(), actual.GetString(), path)
            Case Else
                Assert.AreEqual(expected.GetRawText(), actual.GetRawText(), path)
        End Select
    End Sub

    Friend Shared Function LayoutSuccessor(name As String, oldText As String) As String
        If name <> "anova-all-posthoc" Then Return oldText
        Assert.IsTrue(oldText.Contains("envelope=R6C3:R33C11", StringComparison.Ordinal))
        Assert.IsTrue(oldText.Contains("4|table-4|Table|5x6|placed=true|offset=23,0|gap=1|R29C3:R33C8", StringComparison.Ordinal))
        Return oldText.Replace("envelope=R6C3:R33C11", "envelope=R6C3:R34C11").Replace(
            "4|table-4|Table|5x6|placed=true|offset=23,0|gap=1|R29C3:R33C8", "4|table-4|Table|6x6|placed=true|offset=23,0|gap=1|R29C3:R34C8")
    End Function
End Class
