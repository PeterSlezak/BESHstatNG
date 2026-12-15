Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.Security.Cryptography
Imports System.Text
Imports System.Xml
Imports BESHStatNG.Core.nonparametric


    Public NotInheritable Class FriedmanPlotOptions
        Public Sub New(Optional criticalDifference As Boolean = False, Optional meanRank As Boolean = False)
            Me.CriticalDifference = criticalDifference : Me.MeanRank = meanRank
        End Sub
        Public ReadOnly Property CriticalDifference As Boolean
        Public ReadOnly Property MeanRank As Boolean
        Public ReadOnly Property Any As Boolean
            Get
                Return CriticalDifference OrElse MeanRank
            End Get
        End Property
    End Class

    <DataContract(Name:="FriedmanRankPoint52", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class FriedmanRankPoint
        <DataMember> Private id As Integer
        <DataMember> Private caption As String
        <DataMember> Private rank As Double
        <DataMember> Private sum As Double
        <DataMember> Private normalized As Double
        Friend Sub New(ordinal As Integer, label As String, meanRank As Double, sumRank As Double, normalizedX As Double)
            id = ordinal : caption = label : rank = meanRank : sum = sumRank : normalized = normalizedX
        End Sub

        Friend Sub New(t As FriedmanNemenyiTreatment, domain As Double)
            id = t.Ordinal : caption = DisplayLabel(t.Label, id)
            rank = t.MeanRank : sum = t.SumRank : normalized = (rank - 1.0) / (domain - 1.0)
        End Sub
        Friend Shared Function DisplayLabel(label As String, ordinal As Integer) As String
            Return label.Replace(Convert.ToChar(13), "␍"c).Replace(Convert.ToChar(10), "␊"c).Replace(Convert.ToChar(9), "␉"c) &
                " [" & ordinal.ToString(CultureInfo.InvariantCulture) & "]"
        End Function
        Public ReadOnly Property Ordinal As Integer
            Get
                Return id
            End Get
        End Property
        Public ReadOnly Property Label As String
            Get
                Return caption
            End Get
        End Property
        Public ReadOnly Property MeanRank As Double
            Get
                Return rank
            End Get
        End Property
        Public ReadOnly Property SumRank As Double
            Get
                Return sum
            End Get
        End Property
        Public ReadOnly Property NormalizedX As Double
            Get
                Return normalized
            End Get
        End Property
    End Class

    <DataContract(Name:="FriedmanRankGroup52", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class FriedmanRankGroup
        <DataMember> Private ids As Integer()
        <DataMember> Private leftValue As Double
        <DataMember> Private rightValue As Double
        <DataMember> Private laneValue As Integer
        Friend Sub New(members As Integer(), leftRank As Double, rightRank As Double, lane As Integer)
            ids = DirectCast(members.Clone(), Integer()) : leftValue = leftRank : rightValue = rightRank : laneValue = lane
        End Sub

        Friend Sub New(points As FriedmanRankPoint(), lane As Integer)
            ids = points.Select(Function(p) p.Ordinal).ToArray()
            leftValue = points.First().MeanRank : rightValue = points.Last().MeanRank : laneValue = lane
        End Sub
        Public ReadOnly Property Members As Integer()
            Get
                Return CType(ids.Clone(), Integer())
            End Get
        End Property
        Public ReadOnly Property LeftRank As Double
            Get
                Return leftValue
            End Get
        End Property
        Public ReadOnly Property RightRank As Double
            Get
                Return rightValue
            End Get
        End Property
        Public ReadOnly Property Lane As Integer
            Get
                Return laneValue
            End Get
        End Property
    End Class

    ''' <summary>Versioned neutral rank-axis contract. Decisions, not displayed p/CD,
    ''' define maximal groups. Exact rank coordinates are never jittered.</summary>
    <DataContract(Name:="FriedmanPlotSpec52", Namespace:="http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon")>
    Public NotInheritable Class FriedmanPlotSpec
        <DataMember> Private versionValue As Integer = 1
        <DataMember> Private available As Boolean
        <DataMember> Private reason As String
        <DataMember> Private method As String
        <DataMember> Private identity As String
        <DataMember> Private alphaValue As Double
        <DataMember> Private cdValue As Double?
        <DataMember> Private count As Integer
        <DataMember> Private blocks As Integer
        <DataMember> Private domainValue As Double
        <DataMember> Private pointsValue As FriedmanRankPoint() = {}
        <DataMember> Private groupsValue As FriedmanRankGroup() = {}
        <DataMember> Private noInformation As Boolean?
        <DataMember> Private ties As Boolean?
        <DataMember> Private precisionDisagreement As Boolean
        <DataMember> Private sourceStatusValue As FriedmanNemenyiStatus

        'Restores completed published facts without constructing a comparison graph or layout.
        Friend Sub New(storedAvailable As Boolean, storedDiagnostic As String, storedMethod As String, storedIdentity As String,
                       storedAlpha As Double, storedCd As Double?, treatments As Integer, blockCount As Integer, domain As Double,
                       points As FriedmanRankPoint(), groups As FriedmanRankGroup(), noDiscrimination As Boolean?, hasTies As Boolean?,
                       disagreement As Boolean, status As FriedmanNemenyiStatus)
            available = storedAvailable : reason = storedDiagnostic : method = storedMethod : identity = storedIdentity
            alphaValue = storedAlpha : cdValue = storedCd : count = treatments : blocks = blockCount : domainValue = domain
            pointsValue = DirectCast(points.Clone(), FriedmanRankPoint()) : groupsValue = DirectCast(groups.Clone(), FriedmanRankGroup())
            noInformation = noDiscrimination : ties = hasTies : precisionDisagreement = disagreement : sourceStatusValue = status
        End Sub

        Private Sub New()
        End Sub
        Public ReadOnly Property Version As Integer
            Get
                Return versionValue
            End Get
        End Property
        Public ReadOnly Property SourceStatus As FriedmanNemenyiStatus
            Get
                Return sourceStatusValue
            End Get
        End Property
        Public ReadOnly Property AxisMinimum As Double
            Get
                Return 1
            End Get
        End Property
        Public ReadOnly Property AxisMaximum As Double
            Get
                Return count
            End Get
        End Property
        Public ReadOnly Property RulerStartRank As Double
            Get
                Return 1
            End Get
        End Property
        Public ReadOnly Property RulerEndRank As Double?
            Get
                Return If(cdValue.HasValue, CType(1 + cdValue.GetValueOrDefault(), Double?), Nothing)
            End Get
        End Property
        Public ReadOnly Property IsAvailable As Boolean
            Get
                Return available
            End Get
        End Property
        Public ReadOnly Property Diagnostic As String
            Get
                Return reason
            End Get
        End Property
        Public ReadOnly Property MethodIdentifier As String
            Get
                Return method
            End Get
        End Property
        Public ReadOnly Property SourceIdentity As String
            Get
                Return identity
            End Get
        End Property
        Public ReadOnly Property Alpha As Double
            Get
                Return alphaValue
            End Get
        End Property
        Public ReadOnly Property CD As Double?
            Get
                Return cdValue
            End Get
        End Property
        Public ReadOnly Property TreatmentCount As Integer
            Get
                Return count
            End Get
        End Property
        Public ReadOnly Property BlockCount As Integer
            Get
                Return blocks
            End Get
        End Property
        Public ReadOnly Property DomainMaximum As Double
            Get
                Return domainValue
            End Get
        End Property
        Public ReadOnly Property Points As FriedmanRankPoint()
            Get
                Return CType(pointsValue.Clone(), FriedmanRankPoint())
            End Get
        End Property
        Public ReadOnly Property Groups As FriedmanRankGroup()
            Get
                Return CType(groupsValue.Clone(), FriedmanRankGroup())
            End Get
        End Property
        Public ReadOnly Property NoWithinBlockDiscrimination As Boolean?
            Get
                Return noInformation
            End Get
        End Property
        Public ReadOnly Property HasTies As Boolean?
            Get
                Return ties
            End Get
        End Property
        Public ReadOnly Property PValueDecisionDisagreement As Boolean
            Get
                Return precisionDisagreement
            End Get
        End Property
        Public ReadOnly Property NativeAvailable As Boolean
            Get
                Return available AndAlso count <= 60 AndAlso FriedmanPlotScene.MinimumWidth(Me) <= 6000 AndAlso FriedmanPlotScene.MinimumHeight(Me) <= 6000
            End Get
        End Property
        Public ReadOnly Property NativeDiagnostic As String
            Get
                Return If(Not available, reason, If(NativeAvailable, reason, "Excel renderer limit: 60 treatments and 6000-point initial dimensions; inference and portable spec are retained."))
            End Get
        End Property

        Public Shared Function Create(result As FriedmanNemenyiResult) As FriedmanPlotSpec
            If result Is Nothing Then Throw New ArgumentNullException(NameOf(result))
            Dim spec As New FriedmanPlotSpec With {.method = result.MethodIdentifier, .alphaValue = result.Alpha,
                .cdValue = result.CriticalDifference, .count = result.TreatmentCount, .blocks = result.BlockCount,
                .reason = result.Diagnostic, .sourceStatusValue = result.Status, .noInformation = result.NoWithinBlockDiscrimination, .ties = result.HasTies}
            Dim fail As Func(Of String, FriedmanPlotSpec) = Function(message)
                                                                spec.available = False : spec.reason = message
                                                                Return spec
                                                            End Function
            If Not result.IsAvailable Then Return fail("Charts unavailable: " & result.Status.ToString() & ". " & result.Diagnostic)
            Dim k = result.TreatmentCount
            If k < 3 OrElse k > 200 OrElse result.BlockCount < 2 OrElse result.Treatments.Count <> k OrElse
                Not Finite(result.Alpha) OrElse result.Alpha <= 0 OrElse result.Alpha >= 1 OrElse
                Not spec.cdValue.HasValue OrElse Not Finite(spec.cdValue.Value) OrElse spec.cdValue.Value <= 0 Then Return fail("Charts unavailable: invalid inference fields.")
            Dim byId As New Dictionary(Of Integer, FriedmanNemenyiTreatment)
            For Each t In result.Treatments
                If t.Ordinal < 1 OrElse t.Ordinal > k OrElse byId.ContainsKey(t.Ordinal) OrElse Not Finite(t.MeanRank) OrElse Not Finite(t.SumRank) OrElse t.MeanRank < 1 OrElse t.MeanRank > k Then Return fail("Charts unavailable: invalid treatment identity/rank.")
                Try
                    XmlConvert.VerifyXmlChars(t.Label)
                Catch ex As XmlException
                    Return fail("Charts unavailable: treatment label contains invalid XML characters.")
                End Try
                byId.Add(t.Ordinal, t)
            Next
            Dim reject(k - 1, k - 1) As Boolean, seen As New HashSet(Of String)
            If result.Comparisons.Count <> k * (k - 1) \ 2 Then Return fail("Charts unavailable: incomplete comparison graph.")
            ' Canonical IEEE bits avoid net48/net10 differences in shortest-roundtrip
            ' number formatting while retaining the exact source snapshot identity.
            Dim bits As Func(Of Double, String) = Function(value) BitConverter.DoubleToInt64Bits(value).ToString("X16", CultureInfo.InvariantCulture)
            Dim signature As New StringBuilder(result.MethodIdentifier & "|" & result.BlockCount.ToString(CultureInfo.InvariantCulture) & "|" & bits(result.Alpha) & "|" & bits(spec.cdValue.Value))
            For Each t In result.Treatments.OrderBy(Function(p) p.Ordinal)
                signature.Append("|").Append(t.Ordinal.ToString(CultureInfo.InvariantCulture)).Append(":").Append(t.Label.Length.ToString(CultureInfo.InvariantCulture)).Append(":").Append(t.Label).Append(":").Append(bits(t.SumRank))
            Next
            signature.Append("|").Append(result.HasTies.ToString()).Append("|").Append(result.NoWithinBlockDiscrimination.ToString()).Append("|").Append(result.LegacyOmnibusAvailable.ToString()).Append("|").Append(result.Diagnostic)
            For Each pair In result.Comparisons
                Dim a = pair.FirstTreatment.Ordinal, b = pair.SecondTreatment.Ordinal
                If Not byId.ContainsKey(a) OrElse Not byId.ContainsKey(b) OrElse a >= b Then Return fail("Charts unavailable: invalid pair identity.")
                If pair.FirstTreatment.MeanRank <> byId(a).MeanRank OrElse pair.SecondTreatment.MeanRank <> byId(b).MeanRank Then Return fail("Charts unavailable: pair/rank snapshot mismatch.")
                If Not seen.Add(a.ToString(CultureInfo.InvariantCulture) & ":" & b.ToString(CultureInfo.InvariantCulture)) Then Return fail("Charts unavailable: duplicate pair.")
                reject(a - 1, b - 1) = pair.Reject : reject(b - 1, a - 1) = pair.Reject
                signature.Append("|").Append(bits(pair.AdjustedPValue)).Append(":").Append(pair.PValueDecisionDisagreement.ToString())
                spec.precisionDisagreement = spec.precisionDisagreement OrElse pair.PValueDecisionDisagreement
            Next
            For a = 0 To k - 2
                For b = a + 1 To k - 1
                    signature.Append(If(reject(a, b), "1", "0"))
                Next
            Next
            Using hash = SHA256.Create()
                spec.identity = BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(signature.ToString()))).Replace("-", "").ToLowerInvariant()
            End Using
            spec.domainValue = Math.Max(CDbl(k), 1.0 + spec.cdValue.Value)
            spec.pointsValue = result.Treatments.OrderBy(Function(t) t.MeanRank).ThenBy(Function(t) t.SumRank).ThenBy(Function(t) t.Ordinal).Select(Function(t) New FriedmanRankPoint(t, spec.domainValue)).ToArray()
            Dim windows As New List(Of Tuple(Of Integer, Integer))
            For left = 0 To k - 2
                Dim right = left
                For nextIndex = left + 1 To k - 1
                    Dim admissible = True
                    For inner = left To nextIndex - 1
                        If reject(spec.pointsValue(inner).Ordinal - 1, spec.pointsValue(nextIndex).Ordinal - 1) Then admissible = False : Exit For
                    Next
                    If Not admissible Then Exit For
                    right = nextIndex
                Next
                If right > left Then windows.Add(Tuple.Create(left, right))
            Next
            Dim maximal = windows.Where(Function(w) Not windows.Any(Function(other) other IsNot w AndAlso other.Item1 <= w.Item1 AndAlso other.Item2 >= w.Item2)).ToArray()
            Dim groups As New List(Of FriedmanRankGroup)
            For Each w In maximal
                groups.Add(New FriedmanRankGroup(spec.pointsValue.Skip(w.Item1).Take(w.Item2 - w.Item1 + 1).ToArray(), groups.Count))
            Next
            spec.groupsValue = groups.ToArray()
            For a = 1 To k - 1
                For b = a + 1 To k
                    Dim firstId = a, secondId = b
                    If Not reject(a - 1, b - 1) AndAlso Not groups.Any(Function(g) g.Members.Contains(firstId) AndAlso g.Members.Contains(secondId)) Then Return fail("Charts unavailable: stored decisions cannot be represented by contiguous maximal rank groups.")
                Next
            Next
            spec.available = True
            If Not Finite(FriedmanPlotScene.MinimumWidth(spec)) OrElse FriedmanPlotScene.MinimumWidth(spec) > 16000 OrElse FriedmanPlotScene.MinimumHeight(spec) > 12000 Then Return fail("Charts unavailable: portable layout exceeds 16000 by 12000 points; no labels/groups are truncated.")
            Return spec
        End Function
        Friend Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function
    End Class
