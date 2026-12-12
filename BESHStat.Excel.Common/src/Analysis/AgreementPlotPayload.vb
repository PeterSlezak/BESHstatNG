Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.Agreement

Public Enum AgreementPlotSeriesRole
    Observations
    Fit
    Unity
    Identity
    Bias
    LowerLimitOfAgreement
    UpperLimitOfAgreement
    SubjectMeans
End Enum

Public Enum AgreementPlotAvailability
    TableOnly
    Available
    Unavailable
End Enum

Public NotInheritable Class AgreementPlotPayloadSeries
    Friend Sub New(role As AgreementPlotSeriesRole, name As String, x As Double(), y As Double(), members As Integer()())
        If x Is Nothing OrElse y Is Nothing OrElse x.Length = 0 OrElse x.Length <> y.Length OrElse
           x.Any(Function(value) Not AgreementPairPreparation.Finite(value)) OrElse
           y.Any(Function(value) Not AgreementPairPreparation.Finite(value)) Then Throw New ArgumentException("The owning fit has invalid or nonfinite plot coordinates.")
        If members IsNot Nothing AndAlso (members.Length <> x.Length OrElse members.Any(Function(indices) indices.Length = 0)) Then
            Throw New InvalidOperationException("Plot points do not agree with the captured contributor indices.")
        End If
        Me.Role = role
        Me.Name = name
        XValues = Array.AsReadOnly(DirectCast(x.Clone(), Double()))
        YValues = Array.AsReadOnly(DirectCast(y.Clone(), Double()))
        Contributors = If(members Is Nothing, Nothing, Array.AsReadOnly(members.Select(
            Function(indices) DirectCast(Array.AsReadOnly(DirectCast(indices.Clone(), Integer())), IReadOnlyList(Of Integer))).ToArray()))
    End Sub

    Public ReadOnly Property Role As AgreementPlotSeriesRole
    Public ReadOnly Property Name As String
    Public ReadOnly Property XValues As IReadOnlyList(Of Double)
    Public ReadOnly Property YValues As IReadOnlyList(Of Double)
    ''' <summary>Zero-based admitted pair indices per point. Reference lines have no contributors.</summary>
    Public ReadOnly Property Contributors As IReadOnlyList(Of IReadOnlyList(Of Integer))
    Public ReadOnly Property ConnectPoints As Boolean
        Get
            Return Role <> AgreementPlotSeriesRole.Observations AndAlso Role <> AgreementPlotSeriesRole.SubjectMeans
        End Get
    End Property
End Class

''' <summary>Neutral same-fit payload. The current workbook transport and approved Office writer do not support it.</summary>
Public NotInheritable Class AgreementPlotPayload
    Private Sub New(method As AgreementMethod, availability As AgreementPlotAvailability, reason As String,
                    title As String, xLabel As String, yLabel As String, accessibleDescription As String,
                    series As IEnumerable(Of AgreementPlotPayloadSeries), commonMinimum As Double?, commonMaximum As Double?)
        Me.Method = method
        Me.Availability = availability
        Me.Reason = reason
        Me.Title = title
        Me.XLabel = xLabel
        Me.YLabel = yLabel
        Me.AccessibleDescription = accessibleDescription
        Me.Series = Array.AsReadOnly(series.ToArray())
        Me.CommonMinimum = commonMinimum
        Me.CommonMaximum = commonMaximum
    End Sub

    Public ReadOnly Property Method As AgreementMethod
    Public ReadOnly Property Availability As AgreementPlotAvailability
    Public ReadOnly Property Reason As String
    Public ReadOnly Property Title As String
    Public ReadOnly Property XLabel As String
    Public ReadOnly Property YLabel As String
    Public ReadOnly Property AccessibleDescription As String
    Public ReadOnly Property Series As IReadOnlyList(Of AgreementPlotPayloadSeries)
    Public ReadOnly Property CommonMinimum As Double?
    Public ReadOnly Property CommonMaximum As Double?

    Friend Shared Function TableOnly(method As AgreementMethod) As AgreementPlotPayload
        Return Empty(method, AgreementPlotAvailability.TableOnly, "The selected agreement method has table output only.")
    End Function

    Public Shared Function FromFitted(model As PassinbBablok) As AgreementPlotPayload
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Return PassingBablok(model.GetCompletedFit(), Nothing)
    End Function

    Friend Shared Function PassingBablok(completed As PassinbBablok.CompletedFit, prepared As PreparedAgreementPairs) As AgreementPlotPayload
        Dim data = completed.PlotData()
        If prepared IsNot Nothing Then
            If Not prepared.IsNumeric OrElse Not String.Equals(data.XName, prepared.ReferenceName, StringComparison.Ordinal) OrElse
               Not String.Equals(data.YName, prepared.TestName, StringComparison.Ordinal) Then
                Throw New InvalidOperationException("The completed Passing-Bablok roles differ from the bound input roles.")
            End If
            If completed.Grouped Then
                If prepared.KeyName IsNot Nothing AndAlso Not String.Equals(prepared.KeyName, completed.GroupLabel, StringComparison.Ordinal) Then
                    Throw New InvalidOperationException("The completed Passing-Bablok group label differs from the bound native role.")
                End If
                Dim keys = completed.CopyGroupKeys()
                If keys.Length <> prepared.Pairs.Count OrElse
                   Not keys.Select(Function(key, index) prepared.Pairs(index).Key IsNot Nothing AndAlso
                        LegacyAgreementCapture.SamePrimitive(key, prepared.Pairs(index).Key.Value)).All(Function(matches) matches) Then
                    Throw New InvalidOperationException("The completed Passing-Bablok group keys differ from the bound input order or values.")
                End If
            End If
        End If
        Return Regression(AgreementMethod.PassingBablok, prepared, data.XValues, data.YValues,
            data.XName, data.YName, data.Title, data.MinX, data.MaxX, data.Intercept, data.Slope)
    End Function

    Public Shared Function FromFitted(model As WeightedDemingRegression) As AgreementPlotPayload
        Return FromVerifiedNativeFit(model, Nothing)
    End Function

    Friend Shared Function FromVerifiedNativeFit(model As WeightedDemingRegression, prepared As PreparedAgreementPairs) As AgreementPlotPayload
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Dim data = model.GetFittedPlotData()
        Return Regression(AgreementMethod.Deming, prepared, data.XValues, data.YValues,
            data.XName, data.YName, data.Title, data.MinX, data.MaxX, data.Intercept, data.Slope)
    End Function

    Public Shared Function FromFitted(model As LinConcordanceCorrelation, Optional title As String = "Lin concordance plot") As AgreementPlotPayload
        Return FromVerifiedNativeFit(model, Nothing, title)
    End Function

    Friend Shared Function FromVerifiedNativeFit(model As LinConcordanceCorrelation, prepared As PreparedAgreementPairs,
                                                 Optional title As String = "Lin concordance plot") As AgreementPlotPayload
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Return Concordance(prepared, model.GetFittedPlotData(AgreementPlotPolicy.DisplayTitle(title, "Lin concordance plot")))
    End Function

    ''' <summary>Projection for the historical native route, whose fit may carry only partial source evidence.</summary>
    Public Shared Function FromFitted(model As BlandAltmanAgreement) As AgreementPlotPayload
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        Return Bland(model.GetFittedPlotData(), model.Result, 0, model.Options.PlotMode, Nothing, Nothing)
    End Function

    Private Shared Function Empty(method As AgreementMethod, availability As AgreementPlotAvailability, reason As String) As AgreementPlotPayload
        Return New AgreementPlotPayload(method, availability, reason, Nothing, Nothing, Nothing, Nothing,
            Array.Empty(Of AgreementPlotPayloadSeries)(), Nothing, Nothing)
    End Function

    Friend Shared Function Regression(method As AgreementMethod, prepared As PreparedAgreementPairs, x As Double(), y As Double(),
                                       xLabel As String, yLabel As String, title As String, minimum As Double, maximum As Double,
                                       intercept As Double, slope As Double) As AgreementPlotPayload
        VerifyObservations(prepared, x, y)
        Try
            Dim references = AgreementPlotPolicy.Regression(minimum, maximum, intercept, slope)
            Dim series As AgreementPlotPayloadSeries() = {Observed(x, y, If(prepared Is Nothing, Nothing, OrdinaryMembership(x.Length))),
                Reference(AgreementPlotSeriesRole.Fit, references(0)), Reference(AgreementPlotSeriesRole.Unity, references(1))}
            Return New AgreementPlotPayload(method, AgreementPlotAvailability.Available, Nothing, title, xLabel, yLabel,
                AgreementPlotPolicy.DescribeRegression(title, xLabel, yLabel), series, Nothing, Nothing)
        Catch ex As ArgumentException
            Return Empty(method, AgreementPlotAvailability.Unavailable, ex.Message)
        Catch ex As OverflowException
            Return Empty(method, AgreementPlotAvailability.Unavailable, "The regression plot geometry exceeds finite coordinates.")
        End Try
    End Function

    Friend Shared Function Concordance(prepared As PreparedAgreementPairs, data As LinConcordancePlotData) As AgreementPlotPayload
        VerifyObservations(prepared, data.XValues, data.YValues)
        Try
            If Not AgreementPairPreparation.Finite(data.MinValue) OrElse Not AgreementPairPreparation.Finite(data.MaxValue) OrElse
               data.MinValue >= data.MaxValue Then Throw New ArgumentException("The common axis limits are unavailable.")
            Dim references = AgreementPlotPolicy.Identity(data.MinValue, data.MaxValue)
            Dim series As AgreementPlotPayloadSeries() = {Observed(data.XValues, data.YValues, If(prepared Is Nothing, Nothing, OrdinaryMembership(data.XValues.Length))),
                Reference(AgreementPlotSeriesRole.Identity, references(0))}
            Return New AgreementPlotPayload(AgreementMethod.LinConcordance, AgreementPlotAvailability.Available, Nothing, data.Title,
                data.XName, data.YName, AgreementPlotPolicy.DescribeIdentity(data.Title, data.XName, data.YName), series, data.MinValue, data.MaxValue)
        Catch ex As ArgumentException
            Return Empty(AgreementMethod.LinConcordance, AgreementPlotAvailability.Unavailable, ex.Message)
        End Try
    End Function

    Friend Shared Function Bland(data As BlandAltmanPlotData, result As BlandAltmanResult, admittedCount As Integer,
                                  plotMode As RepeatedBlandAltmanPlotMode, fittedIndices As Integer(), means As Integer()()) As AgreementPlotPayload
        If fittedIndices IsNot Nothing Then
            Dim retained As New HashSet(Of Integer)(fittedIndices)
            If fittedIndices.Any(Function(index) index < 0 OrElse index >= admittedCount) OrElse retained.Count <> fittedIndices.Length OrElse
               means.SelectMany(Function(indices) indices).Any(Function(index) Not retained.Contains(index)) Then
                Throw New InvalidOperationException("Bland-Altman reported invalid source membership.")
            End If
        End If
        Try
            Dim meansOnly = result.UsedRepeatedModel AndAlso plotMode = RepeatedBlandAltmanPlotMode.SubjectMeansOnly AndAlso
                result.SubjectMeanPlotX IsNot Nothing AndAlso result.SubjectMeanPlotX.Length > 0
            Dim members = If(meansOnly, means, If(fittedIndices Is Nothing, Nothing, fittedIndices.Select(Function(index) New Integer() {index}).ToArray()))
            Dim references = AgreementPlotPolicy.Bland(data.XValues, data.Bias, data.LowerLoA, data.UpperLoA,
                data.ShowSubjectMeans, data.SubjectMeanX, data.SubjectMeanY)
            Dim series As New List(Of AgreementPlotPayloadSeries) From {
                New AgreementPlotPayloadSeries(If(meansOnly, AgreementPlotSeriesRole.SubjectMeans, AgreementPlotSeriesRole.Observations),
                    If(meansOnly, "Subject means", "Observed pairs"), data.XValues, data.YValues, members),
                Reference(AgreementPlotSeriesRole.Bias, references(0)),
                Reference(AgreementPlotSeriesRole.LowerLimitOfAgreement, references(1)),
                Reference(AgreementPlotSeriesRole.UpperLimitOfAgreement, references(2))}
            If data.ShowSubjectMeans Then series.Add(New AgreementPlotPayloadSeries(AgreementPlotSeriesRole.SubjectMeans,
                references(3).Name, references(3).XValues, references(3).YValues, means))
            Return New AgreementPlotPayload(AgreementMethod.BlandAltman, AgreementPlotAvailability.Available, Nothing, data.Title,
                data.XLabel, data.YLabel, AgreementPlotPolicy.DescribeBland(data.Title, data.XLabel, data.YLabel, result), series, Nothing, Nothing)
        Catch ex As ArgumentException
            Return Empty(AgreementMethod.BlandAltman, AgreementPlotAvailability.Unavailable, ex.Message)
        Catch ex As OverflowException
            Return Empty(AgreementMethod.BlandAltman, AgreementPlotAvailability.Unavailable, "The agreement plot geometry exceeds finite coordinates.")
        End Try
    End Function

    Private Shared Function Observed(x As Double(), y As Double(), members As Integer()()) As AgreementPlotPayloadSeries
        Return New AgreementPlotPayloadSeries(AgreementPlotSeriesRole.Observations, "Observed pairs", x, y, members)
    End Function

    Private Shared Function Reference(role As AgreementPlotSeriesRole, line As AgreementPlotSeries) As AgreementPlotPayloadSeries
        Return New AgreementPlotPayloadSeries(role, AgreementPlotPolicy.ReferenceLabel(line.Name), line.XValues, line.YValues, Nothing)
    End Function

    Private Shared Function OrdinaryMembership(size As Integer) As Integer()()
        Return Enumerable.Range(0, size).Select(Function(index) New Integer() {index}).ToArray()
    End Function

    Private Shared Sub VerifyObservations(prepared As PreparedAgreementPairs, x As Double(), y As Double())
        If prepared Is Nothing Then Return
        If x.Length <> prepared.Pairs.Count OrElse y.Length <> prepared.Pairs.Count Then Throw New InvalidOperationException("The fit changed the admitted pair axis.")
        For i = 0 To x.Length - 1
            Dim pair = prepared.Pairs(i)
            If BitConverter.DoubleToInt64Bits(x(i)) <> BitConverter.DoubleToInt64Bits(DirectCast(pair.Reference.Value, Double)) OrElse
               BitConverter.DoubleToInt64Bits(y(i)) <> BitConverter.DoubleToInt64Bits(DirectCast(pair.Test.Value, Double)) Then
                Throw New InvalidOperationException("Fitted plot observations differ from the bound input order or values.")
            End If
        Next
    End Sub
End Class
