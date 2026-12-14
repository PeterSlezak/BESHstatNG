Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Text.RegularExpressions
Imports System.Threading
Imports BESHStatNG.Core

''' <summary>Detached ordered distances and original admitted identities for one descriptive symmetry plot.</summary>
Public NotInheritable Class SymmetryPlotSpec
    Friend Const UpperAxis As String = "Upper distance to median"
    Friend Const LowerAxis As String = "Lower distance to median"
    Friend Const ObservedSeries As String = "Symmetry data"
    Friend Const IdentitySeries As String = "Identity reference (y = x)"
    Friend Const InsufficientGeometry As String = "Symmetry geometry requires at least two admitted observations."
    Friend Const NonfiniteGeometry As String = "Symmetry geometry requires finite admitted observations."
    Friend Const UnrepresentableGeometry As String = "The median, distances or enclosing axes are not finitely representable."
    Friend Const TooManyPoints As String = "Symmetry geometry exceeds the 50,000-point limit. The complete result tables are retained."
    Friend Const MaximumPoints As Integer = 50000
    Private Shared ReadOnly BareRange As New Regex("\A\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\z", RegexOptions.CultureInvariant)

    Friend Sub New(groupIndex As Integer, label As String, method As AssumptionSymmetryMethod, observations As Double(),
                   ordinals As Integer(), median As Double?, sources As IEnumerable(Of UnivariateObservationSource), plot As StatisticalPlotSpec,
                   Optional inference As SymmetryInference = Nothing)
        Me.GroupIndex = groupIndex
        Me.GroupId = "group-" & (groupIndex + 1).ToString(CultureInfo.InvariantCulture)
        Me.GroupLabel = label
        Me.Method = method
        Me.Observations = Array.AsReadOnly(DirectCast(observations.Clone(), Double()))
        Me.SortedOrdinals = Array.AsReadOnly(DirectCast(ordinals.Clone(), Integer()))
        Me.Median = median
        Me.Sources = Array.AsReadOnly(sources.ToArray())
        Me.Plot = plot
        Me.Inference = inference
    End Sub

    Public ReadOnly Property GroupIndex As Integer
    Public ReadOnly Property GroupId As String
    Public ReadOnly Property GroupLabel As String
    Public ReadOnly Property Method As AssumptionSymmetryMethod
    Public ReadOnly Property Observations As IReadOnlyList(Of Double)
    ''' <summary>Zero-based admitted ordinals in increasing order of value, with ties in original order.</summary>
    Public ReadOnly Property SortedOrdinals As IReadOnlyList(Of Integer)
    Public ReadOnly Property Median As Double?
    Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
    Public ReadOnly Property Plot As StatisticalPlotSpec
    ''' <summary>Stored report inference, absent for standalone geometry.</summary>
    Public ReadOnly Property Inference As SymmetryInference

    Friend Function WithInference(inference As SymmetryInference) As SymmetryPlotSpec
        Return New SymmetryPlotSpec(GroupIndex, GroupLabel, Method, Observations.ToArray(), SortedOrdinals.ToArray(),
                                    Median, Sources, Plot, inference)
    End Function
    Public ReadOnly Property Available As Boolean
        Get
            Return Plot.Available
        End Get
    End Property
    Public ReadOnly Property Diagnostic As String
        Get
            Return Plot.Diagnostic
        End Get
    End Property

    Public Shared Function Build(groupIndex As Integer, groupLabel As String, admitted As Double(), method As AssumptionSymmetryMethod,
                                 Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing,
                                 Optional cancellation As CancellationToken = Nothing) As SymmetryPlotSpec
        If admitted Is Nothing Then Throw New ArgumentNullException(NameOf(admitted))
        If groupIndex < 0 OrElse groupIndex = Integer.MaxValue Then Throw New ArgumentOutOfRangeException(NameOf(groupIndex))
        If Not [Enum].IsDefined(GetType(AssumptionSymmetryMethod), method) Then Throw New ArgumentOutOfRangeException(NameOf(method))
        cancellation.ThrowIfCancellationRequested()
        Dim label = If(groupLabel, "")
        Dim sample = DirectCast(admitted.Clone(), Double())
        Dim mapped = If(sources, Enumerable.Empty(Of UnivariateObservationSource)()).ToArray()
        ValidateSources(groupIndex, sample.Length, mapped)
        Dim id = "group-" & (groupIndex + 1).ToString(CultureInfo.InvariantCulture)
        Dim key = "symmetry:" & id, title = "Symmetry plot - " & label
        Dim ordinals = Array.Empty(Of Integer)()
        Dim median As Double? = Nothing
        Dim unavailable As Func(Of String, SymmetryPlotSpec) =
            Function(reason) New SymmetryPlotSpec(groupIndex, label, method, sample, ordinals, median, mapped,
                New StatisticalPlotSpec(key, title, UpperAxis, LowerAxis,
                    Double.NaN, Double.NaN, Double.NaN, Double.NaN, Double.NaN, Double.NaN, False,
                    Array.Empty(Of StatisticalPlotSeries)(), reason, False))

        If sample.Length < 2 Then Return unavailable(InsufficientGeometry)
        If sample.Any(Function(value) Not Finite(value)) Then Return unavailable(NonfiniteGeometry)
        If sample.Length \ 2 + 2 > MaximumPoints Then Return unavailable(TooManyPoints)
        ordinals = Enumerable.Range(0, sample.Length).OrderBy(Function(index) sample(index)).ThenBy(Function(index) index).ToArray()
        Dim ordered = ordinals.Select(Function(index) sample(index)).ToArray()
        'The legacy median routine sorts its argument. Keep the paired ordinal order detached from that scratch array.
        Dim midpoint = StatFunc.Median(DirectCast(ordered.Clone(), Double()))
        If Not Finite(midpoint) Then Return unavailable(UnrepresentableGeometry)
        median = midpoint
        cancellation.ThrowIfCancellationRequested()
        Dim captured = SymmetrySeriesData.FromSorted(ordered, midpoint)
        Try
            Dim series = {New StatisticalPlotSeries(ObservedSeries, captured.XValues, captured.YValues, True, False, color:=0),
                          New StatisticalPlotSeries(IdentitySeries, captured.ReferenceX, captured.ReferenceY, False, True, color:=0)}
            Dim plot As New StatisticalPlotSpec(key, title, UpperAxis, LowerAxis, 0, captured.Axis.Max, captured.Axis.Scale,
                                                0, captured.Axis.Max, captured.Axis.Scale, False, series)
            Return New SymmetryPlotSpec(groupIndex, label, method, sample, ordinals, median, mapped, plot)
        Catch ex As ArgumentException
            Return unavailable(UnrepresentableGeometry)
        End Try
    End Function

    Friend Shared Sub ValidateSources(groupIndex As Integer, count As Integer, sources As IEnumerable(Of UnivariateObservationSource))
        Dim ids As New HashSet(Of Integer)
        Dim cells As New HashSet(Of (String, String, Integer, Integer))
        For Each source In sources
            If source Is Nothing OrElse source.GroupIndex <> groupIndex OrElse source.ObservationIndex < 0 OrElse
                source.ObservationIndex >= count OrElse Not ids.Add(source.ObservationIndex) OrElse
                source.SelectedRow < 0 OrElse source.SelectedRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
                source.SelectedColumn < 0 OrElse source.SelectedColumn > SpreadsheetRangeAddress.ExcelMaxColumns OrElse
                source.WorksheetRow < 0 OrElse source.WorksheetRow > SpreadsheetRangeAddress.ExcelMaxRows OrElse
                source.WorksheetColumn < 0 OrElse source.WorksheetColumn > SpreadsheetRangeAddress.ExcelMaxColumns Then
                Throw New ArgumentException("Invalid, duplicate or out-of-range symmetry source identity.")
            End If
            If BareRange.IsMatch(source.Address) Then
                Dim selected = SpreadsheetRangeAddress.Parse(source.Address)
                If Not AxisFits(source.SelectedRow, source.WorksheetRow, selected.StartRow, selected.EndRow) OrElse
                    Not AxisFits(source.SelectedColumn, source.WorksheetColumn, selected.StartColumn, selected.EndColumn) Then
                    Throw New ArgumentException("Stored symmetry source disagrees with its selected range.")
                End If
            End If
            If source.WorksheetRow > 0 AndAlso source.WorksheetColumn > 0 AndAlso
                Not cells.Add((source.WorkbookId, If(source.WorksheetId.Length > 0, "id:" & source.WorksheetId,
                    "name:" & source.WorksheetName.ToUpperInvariant()), source.WorksheetRow, source.WorksheetColumn)) Then
                Throw New ArgumentException("Two symmetry observations have the same known worksheet cell.")
            End If
        Next
    End Sub

    Private Shared Function AxisFits(relative As Integer, physical As Integer, first As Integer, last As Integer) As Boolean
        Return relative <= last - first + 1 AndAlso (physical = 0 OrElse
            (physical >= first AndAlso physical <= last AndAlso (relative = 0 OrElse physical = first + relative - 1)))
    End Function

    Friend Shared Function Finite(value As Double) As Boolean
        Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
    End Function
End Class

''' <summary>The already prepared report's binary64 pair or explicit unavailability.</summary>
Public NotInheritable Class SymmetryInference
    Friend Sub New(statistic As Double?, probability As Double?)
        If statistic.HasValue <> probability.HasValue OrElse (statistic.HasValue AndAlso
            (Not SymmetryPlotSpec.Finite(statistic.Value) OrElse Not SymmetryPlotSpec.Finite(probability.Value) OrElse
             probability.Value < 0.0R OrElse probability.Value > 1.0R)) Then
            Throw New ArgumentException("Symmetry inference requires a finite statistic and probability or a paired unavailable state.")
        End If
        Me.Statistic = statistic
        Me.Probability = probability
    End Sub

    Public ReadOnly Property Statistic As Double?
    Public ReadOnly Property Probability As Double?

    Friend Shared Function FromReportCells(statistic As Object, probability As Object) As SymmetryInference
        If statistic Is Nothing AndAlso probability Is Nothing Then Return New SymmetryInference(Nothing, Nothing)
        If Not TypeOf statistic Is Double OrElse Not TypeOf probability Is Double Then
            Throw New ArgumentException("Invalid symmetry inference cell types.")
        End If
        Return New SymmetryInference(CDbl(statistic), CDbl(probability))
    End Function
End Class
