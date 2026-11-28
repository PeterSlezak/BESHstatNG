Option Explicit On
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Security
Imports System.Text
Imports BESHStatNG.parametric

Namespace ExcelCommon
    ''' <summary>Immutable display facts from the very same inference used by the report.
    ''' The legacy mutable array object is created only as a renderer-consumption copy.</summary>
    Public NotInheritable Class HsuMcbBoundSpec58
        Private ReadOnly _labels As String()
        Private Sub New(source As HsuMcbResult56, labels As String(), scale As ChartAxisScaleResult, height As Double, diagnostic As String)
            Me.Source=source : _labels=DirectCast(labels.Clone(),String()) : Me.Scale=scale : Me.Height=height : Me.Diagnostic=diagnostic
        End Sub
        Public ReadOnly Property Source As HsuMcbResult56
        Public ReadOnly Property Scale As ChartAxisScaleResult
        Public ReadOnly Property Height As Double
        Public ReadOnly Property Width As Double = 900
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property Available As Boolean
            Get
                Return Diagnostic=""
            End Get
        End Property
        Public ReadOnly Property Labels As IReadOnlyList(Of String)
            Get
                Return Array.AsReadOnly(DirectCast(_labels.Clone(),String()))
            End Get
        End Property
        Public ReadOnly Property ProcedureName As String
            Get
                Return If(Source.Direction=BestDirection.HighestMean,"Hsu MCB (highest)","Hsu MCB (lowest)")
            End Get
        End Property
        Public ReadOnly Property AxisTitle As String = "Mean minus best of other means"
        Public Function ToPlotData() As MultipleComparisonPlotData
            If Not Available Then Throw New InvalidOperationException(Diagnostic)
            Return New MultipleComparisonPlotData With {.ProcedureName=ProcedureName,.Alpha=Source.Alpha,.Labels=DirectCast(_labels.Clone(),String()),
                .Estimates=Source.Comparisons.Select(Function(r) r.Estimate).ToArray(),.LowerLimits=Source.Comparisons.Select(Function(r) r.Lower).ToArray(),.UpperLimits=Source.Comparisons.Select(Function(r) r.Upper).ToArray()}
        End Function
        Private Shared Function Wrap(value As String) As String
            Dim lines As New List(Of String)
            While value.Length>40
                Dim cut=value.LastIndexOf(" "c,40,40)
                If cut<16 Then cut=40
                If Char.IsHighSurrogate(value(cut-1)) Then cut-=1
                lines.Add(value.Substring(0,cut)) : value=value.Substring(cut)
                If value.StartsWith(" ",StringComparison.Ordinal) Then value=value.Substring(1)
            End While
            lines.Add(value) : Return String.Join(vbLf,lines)
        End Function
        Private Shared Function ValidUtf16(value As String) As Boolean
            Dim i=0
            While i<value.Length
                If Char.IsHighSurrogate(value(i)) Then
                    If i+1>=value.Length OrElse Not Char.IsLowSurrogate(value(i+1)) Then Return False
                    i+=2
                Else
                    If Char.IsLowSurrogate(value(i)) Then Return False
                    i+=1
                End If
            End While
            Return True
        End Function
        Public Shared Function SuggestedHeight(labels As IEnumerable(Of String)) As Double
            Dim values=labels.ToArray()
            If values.Length=0 OrElse values.Any(Function(value) value Is Nothing) Then Throw New ArgumentException("Nonempty comparison labels are required.")
            Dim lines=values.Max(Function(value) value.Split(ChrW(10)).Length)
            Return Math.Max(320,150+CDbl(values.Length)*Math.Max(32,CDbl(lines)*11+12))
        End Function
        Public Shared Function Build(result As HsuMcbResult56) As HsuMcbBoundSpec58
            Dim unavailable As Func(Of String,HsuMcbBoundSpec58)=Function(reason) New HsuMcbBoundSpec58(result,{},Nothing,0,reason)
            If result Is Nothing OrElse Not result.Available Then Return unavailable(If(result Is Nothing,"No Hsu MCB inference.",result.Diagnostic))
            If result.Comparisons.Count>20 Then Return unavailable("Hsu MCB bound chart: limit is 20 groups; inference/tables remain available.")
            Dim labels As New List(Of String)
            For Each row In result.Comparisons
                Dim label=HsuMcbPrepared57.Display(row.Group)
                If label.Length>240 OrElse label.Any(Function(c) Char.IsControl(c)) OrElse Not ValidUtf16(label) Then Return unavailable("Hsu MCB bound chart: group identity/label limit is 240 UTF-16 units, valid Unicode without control characters; tables remain available.")
                If Not {row.Estimate,row.Lower,row.Upper,row.Upper-row.Estimate,row.Estimate-row.Lower}.All(Function(v) Dunnett53.Finite(v)) OrElse row.Lower>row.Estimate OrElse row.Upper<row.Estimate OrElse row.Lower>0 OrElse row.Upper<0 Then Return unavailable("Hsu MCB bound chart: finite zero-containing bounds/error amounts are not representable; tables remain available.")
                labels.Add(Wrap(label) & vbLf & "vs best of others; " & If(row.Boundary,"boundary candidate",If(row.Retained,"retained candidate","excluded candidate")))
            Next
            Dim lo=Math.Min(0,result.Comparisons.Min(Function(r) r.Lower)),hi=Math.Max(0,result.Comparisons.Max(Function(r) r.Upper))
            Dim scale=ChartAxisScalingCore.Compute(lo,hi)
            If Not {scale.Min,scale.Max,scale.Scale,scale.Max-scale.Min}.All(Function(v) Dunnett53.Finite(v)) OrElse scale.Scale<=0 OrElse scale.Min>lo OrElse scale.Max<hi OrElse scale.Max<=scale.Min Then Return unavailable("Hsu MCB bound chart: numeric axis is not representable; tables remain available.")
            Dim height=SuggestedHeight(labels)
            If height>6000 Then Return unavailable("Hsu MCB bound chart: 6000-point dimension limit; tables remain available.")
            Return New HsuMcbBoundSpec58(result,labels.ToArray(),scale,height,"")
        End Function
        Private Shared Function N(value As Double) As String
            Return value.ToString("R",CultureInfo.InvariantCulture)
        End Function
        ''' <summary>Portable illustration only, not a native Excel screenshot. Exact data
        ''' and affine transform are recorded on each interval for independent inspection.</summary>
        Public Function ToSvg() As String
            If Not Available Then Throw New InvalidOperationException(Diagnostic)
            Dim text As New StringBuilder,span=Scale.Max-Scale.Min,left=90.0,right=850.0
            Dim x As Func(Of Double,Double)=Function(value) left+((value-Scale.Min)/span)*(right-left)
            Dim esc As Func(Of String,String)=Function(value) SecurityElement.Escape(value)
            text.Append("<svg xmlns=""http://www.w3.org/2000/svg"" width=""900"" height=""").Append(N(Height)).Append(""" viewBox=""0 0 900 ").Append(N(Height)).Append(""" role=""img"" aria-label=""Hsu constrained MCB simultaneous bounds; portable illustration"">")
            text.Append("<rect width=""100%"" height=""100%"" fill=""white""/><g font-family=""Arial,sans-serif"" fill=""#242424"">")
            Dim title=ComparisonChartPolicy35.BuildTitle(ToPlotData()).Split(ChrW(10))
            text.Append("<text x=""450"" y=""25"" text-anchor=""middle"" font-size=""16"">").Append(esc(title(0))).Append("</text><text x=""450"" y=""46"" text-anchor=""middle"" font-size=""13"">").Append(esc(title(1))).Append("</text>")
            text.Append("<text x=""450"" y=""65"" text-anchor=""middle"" font-size=""10"">Portable illustration; zero endpoints are weak bounds, not equivalence or strict superiority</text>")
            Dim bottom=Height-45
            text.Append("<line id=""zero"" x1=""").Append(N(x(0))).Append(""" x2=""").Append(N(x(0))).Append(""" y1=""80"" y2=""").Append(N(bottom)).Append(""" stroke=""#787878"" stroke-dasharray=""5 4""/>")
            For i=0 To 5
                Dim value=Scale.Min+span*i/5,px=x(value)
                text.Append("<line x1=""").Append(N(px)).Append(""" x2=""").Append(N(px)).Append(""" y1=""").Append(N(bottom)).Append(""" y2=""").Append(N(bottom+5)).Append(""" stroke=""#555""/><text x=""").Append(N(px)).Append(""" y=""").Append(N(bottom+20)).Append(""" text-anchor=""middle"" font-size=""11"">").Append(value.ToString("G4",CultureInfo.InvariantCulture)).Append("</text>")
            Next
            For i=0 To Source.Comparisons.Count-1
                'Height reserves 150 points for title/axis; each complete row band
                'must accommodate all measured label lines plus marker/endcap space.
                Dim row=Source.Comparisons(i),y=90+(i+1)*(Height-150)/Source.Comparisons.Count,px=x(row.Estimate),lx=x(row.Lower),ux=x(row.Upper)
                text.Append("<g id=""row-").Append(i).Append(""" data-id=""").Append(esc(row.Group.Id)).Append(""" data-estimate=""").Append(N(row.Estimate)).Append(""" data-lower=""").Append(N(row.Lower)).Append(""" data-upper=""").Append(N(row.Upper)).Append(""" data-retained=""").Append(row.Retained.ToString().ToLowerInvariant()).Append(""">")
                text.Append("<title>").Append(esc(HsuMcbPrepared57.Display(row.Group) & "; references: " & String.Join(", ",row.BestOtherIds) & "; " & HsuMcbPrepared57.CandidateText(Source,row))).Append("</title>")
                text.Append("<path d=""M ").Append(N(lx)).Append(" ").Append(N(y)).Append(" H ").Append(N(ux)).Append(" M ").Append(N(lx)).Append(" ").Append(N(y-4)).Append(" V ").Append(N(y+4)).Append(" M ").Append(N(ux)).Append(" ").Append(N(y-4)).Append(" V ").Append(N(y+4)).Append(""" fill=""none"" stroke=""#1f4e79"" stroke-width=""1.25""/><circle cx=""").Append(N(px)).Append(""" cy=""").Append(N(y)).Append(""" r=""3.5"" fill=""#1f4e79""/>")
                Dim lines=_labels(i).Split(ChrW(10))
                'Conservative one-em-per-UTF16-unit bound for the declared
                '10px label font also keeps wide Latin/CJK lines inside canvas.
                Dim halfWidth=lines.Max(Function(line) line.Length)*5.0
                Dim anchor=Math.Max(12+halfWidth,Math.Min(Width-12-halfWidth,px))
                For j=0 To lines.Length-1
                    text.Append("<text x=""").Append(N(anchor)).Append(""" y=""").Append(N(y-10-(lines.Length-1-j)*11)).Append(""" text-anchor=""middle"" font-size=""10"">").Append(esc(lines(j))).Append("</text>")
                Next
                text.Append("</g>")
            Next
            text.Append("<text x=""470"" y=""").Append(N(Height-8)).Append(""" text-anchor=""middle"" font-size=""12"">").Append(AxisTitle).Append("</text></g></svg>")
            Return text.ToString()
        End Function
    End Class
End Namespace
