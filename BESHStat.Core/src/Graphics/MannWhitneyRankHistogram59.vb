Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Globalization
Imports System.Linq

'Minimal categorical renderer input: ranks have no bin width or density.
Public Interface ICategoricalHistogramSeries
    ReadOnly Property Name As String
    ReadOnly Property PlotValues As Double()
    ReadOnly Property PerGroupPercent As Double()
End Interface
Public Interface ICategoricalHistogramData
    ReadOnly Property BinMidpoints As Double()
    ReadOnly Property RenderSeries As ICategoricalHistogramSeries()
    ReadOnly Property Options As CategoricalHistogramOptions
End Interface

Public NotInheritable Class RankFrequencySeries59
    Implements ICategoricalHistogramSeries
    Private ReadOnly _counts As Integer(), _percent As Double()
    Friend Sub New(id As String, label As String, counts As Integer())
        Me.Id=id : Me.Label=If(label, "") : _counts=DirectCast(counts.Clone(),Integer())
        Me.Count=counts.Sum()
        _percent=counts.Select(Function(c) 100.0*c/Me.Count).ToArray()
    End Sub
    Public ReadOnly Property Id As String
    Public ReadOnly Property Label As String
    Public ReadOnly Property Count As Integer
    Public ReadOnly Property Name As String Implements ICategoricalHistogramSeries.Name
        Get
            Return If(Label.Length=0,"(blank)",Label) & " [" & Id & "]"
        End Get
    End Property
    Public ReadOnly Property Counts As IReadOnlyList(Of Integer)
        Get
            Return Array.AsReadOnly(DirectCast(_counts.Clone(),Integer()))
        End Get
    End Property
    Public ReadOnly Property PerGroupPercent As Double() Implements ICategoricalHistogramSeries.PerGroupPercent
        Get
            Return DirectCast(_percent.Clone(),Double())
        End Get
    End Property
    Public ReadOnly Property PlotValues As Double() Implements ICategoricalHistogramSeries.PlotValues
        Get
            Return PerGroupPercent
        End Get
    End Property
End Class

'Captured only from the completed MannWhitney average-rank loop; never ranks again.
Public NotInheritable Class MannWhitneyRankHistogram59
    Implements ICategoricalHistogramData
    Private ReadOnly _ranks As Double(), _series As RankFrequencySeries59()
    Private Sub New(ranks As Double(),series As RankFrequencySeries59(), diagnostic As String)
        _ranks=DirectCast(ranks.Clone(),Double()) : _series=DirectCast(series.Clone(),RankFrequencySeries59())
        Me.Diagnostic=diagnostic
    End Sub
    Friend Shared Function Capture(ranks As Double(), membership As Integer(), label1 As String,label2 As String,finite As Boolean) As MannWhitneyRankHistogram59
        If Not finite OrElse ranks.Length=0 OrElse Not membership.Contains(1) OrElse Not membership.Contains(2) Then Return New MannWhitneyRankHistogram59({}, {}, "Rank histogram requires two nonempty finite admitted groups.")
        Dim categories As New List(Of Double), first As New List(Of Integer), second As New List(Of Integer)
        For i=0 To ranks.Length-1
            If categories.Count=0 OrElse categories(categories.Count-1)<>ranks(i) Then
                categories.Add(ranks(i)) : first.Add(0) : second.Add(0)
            End If
            Dim c=categories.Count-1
            If membership(i)=1 Then first(c)+=1 Else second(c)+=1
        Next
        Dim series={New RankFrequencySeries59("group-1",label1,first.ToArray()),New RankFrequencySeries59("group-2",label2,second.ToArray())}
        Dim reason=If(categories.Count>200,"Rank chart supports at most 200 distinct pooled midranks; inference is retained.","")
        If series.Any(Function(s) s.Name.Length>240 OrElse s.Name.Any(Function(c) Char.IsControl(c))) Then reason="Rank chart labels must be at most 240 UTF-16 units without control characters."
        For Each item In series
            Dim label=item.Name
            For i=0 To label.Length-1
                If Char.IsHighSurrogate(label(i)) AndAlso (i+1=label.Length OrElse Not Char.IsLowSurrogate(label(i+1))) Then reason="Rank chart label contains invalid Unicode."
                If Char.IsLowSurrogate(label(i)) AndAlso (i=0 OrElse Not Char.IsHighSurrogate(label(i-1))) Then reason="Rank chart label contains invalid Unicode."
            Next
        Next
        Return New MannWhitneyRankHistogram59(categories.ToArray(),series,reason)
    End Function
    Public ReadOnly Property Available As Boolean
        Get
            Return Diagnostic.Length=0
        End Get
    End Property
    Public ReadOnly Property Diagnostic As String
    Public ReadOnly Property Categories As IReadOnlyList(Of Double)
        Get
            Return Array.AsReadOnly(DirectCast(_ranks.Clone(),Double()))
        End Get
    End Property
    Public ReadOnly Property Series As IReadOnlyList(Of RankFrequencySeries59)
        Get
            Return Array.AsReadOnly(DirectCast(_series.Clone(),RankFrequencySeries59()))
        End Get
    End Property
    Public ReadOnly Property BinMidpoints As Double() Implements ICategoricalHistogramData.BinMidpoints
        Get
            Return DirectCast(_ranks.Clone(),Double())
        End Get
    End Property
    Public ReadOnly Property RenderSeries As ICategoricalHistogramSeries() Implements ICategoricalHistogramData.RenderSeries
        Get
            Return _series.Cast(Of ICategoricalHistogramSeries).ToArray()
        End Get
    End Property
    Public ReadOnly Property Options As CategoricalHistogramOptions Implements ICategoricalHistogramData.Options
        Get
            Return New CategoricalHistogramOptions With {.PlotType=CategoricalHistogramPlotType.Comparative,.ComparativeOrientation=CategoricalHistogramComparativeOrientation.Vertical}
        End Get
    End Property
End Class
