Option Strict On
Imports BESHStatNG.Core
Imports System
Imports System.Linq
Imports System.Globalization
Imports System.Collections.Generic
Imports System.Xml.Linq
Imports BESHStatNG.Core.parametric

    'Original squared units. Both line roles travel with one exact inference result.
    Public NotInheritable Class CochranVarianceSpec
        Private ReadOnly _labels As String()
        Private Sub New(source As CochranCResult,labels As String(),scale As ChartAxisScaleResult,width As Double,height As Double,diagnostic As String)
            Me.Source=source : _labels=DirectCast(labels.Clone(),String()) : Me.Scale=scale : Me.Width=width : Me.Height=height : Me.Diagnostic=diagnostic
        End Sub
        Public ReadOnly Property Source As CochranCResult
        Public ReadOnly Property Scale As ChartAxisScaleResult
        Public ReadOnly Property Width As Double
        Public ReadOnly Property Height As Double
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
        Public ReadOnly Property Title As String
            Get
                Return "Cochran C variance plot" & vbLf & "Equal replication; alpha=" & Source.Alpha.ToString("G",CultureInfo.InvariantCulture)
            End Get
        End Property
        Public ReadOnly Property CriticalLabel As String
            Get
                Return "Cochran C critical variance (alpha=" & Source.Alpha.ToString("G",CultureInfo.InvariantCulture) & "; " & Source.CriticalCalibration.ToString() & ")"
            End Get
        End Property
        Public Function AccessibleDescription() As String
                If Not Available Then Return Diagnostic
                Return ChartSemanticDescription.Create(Title, "Group / batch identity", "Sample variance (original squared units)",
                    "Unbiased group sample variances. Overall sample variance (N-1) is descriptive; " & CriticalLabel &
                    ". Circle: other group; square/max: observed maximum not flagged; diamond/FLAG: statistically flagged.",
                    seriesNames:=Source.Groups.Select(Function(row) CochranCPrepared.Display(row) & ": " &
                        If(row.IsFlagged, "flagged", If(row.IsObservedMaximum, "observed maximum; not flagged", "not an observed maximum; not flagged"))))
        End Function
        Public Shared Function Build(source As CochranCResult) As CochranVarianceSpec
            Dim unavailable As Func(Of String,CochranVarianceSpec)=Function(reason) New CochranVarianceSpec(source,{},Nothing,0,0,reason)
            If source Is Nothing OrElse Not source.Available Then Return unavailable("Cochran variance plot requires available inference; no chart for undefined C.")
            Dim labels=source.Groups.Select(AddressOf CochranCPrepared.Display).ToArray()
            For Each label In labels
                If label.Length>240 OrElse label.Any(Function(c) Char.IsControl(c)) Then Return unavailable("Cochran variance plot identified labels must be <=240 UTF-16 units without control characters.")
                For i=0 To label.Length-1
                    If Char.IsHighSurrogate(label(i)) AndAlso (i+1=label.Length OrElse Not Char.IsLowSurrogate(label(i+1))) Then Return unavailable("Invalid Unicode label.")
                    If Char.IsLowSurrogate(label(i)) AndAlso (i=0 OrElse Not Char.IsHighSurrogate(label(i-1))) Then Return unavailable("Invalid Unicode label.")
                Next
            Next
            Dim values=source.Groups.Select(Function(g) g.Variance).Concat({source.OverallVariance,source.CriticalVariance}).ToArray()
            If values.Any(Function(v) Double.IsNaN(v) OrElse Double.IsInfinity(v) OrElse v<0) Then Return unavailable("Cochran variance plot requires representable raw-unit points, overall variance and critical variance; inference/tables retained.")
            Dim scale=ChartAxisScalingCore.Compute(0,values.Max())
            If Not {scale.Max,scale.Scale}.All(Function(v) Not Double.IsNaN(v) AndAlso Not Double.IsInfinity(v)) OrElse scale.Max<values.Max() OrElse scale.Scale<=0 Then Return unavailable("Cochran variance axis cannot be represented safely.")
            Dim width=Math.Max(720,120+28*source.GroupCount),chars=Math.Max(3,CInt(Math.Floor((width-120)/source.GroupCount/7)))
            Dim wrapped=labels.Select(Function(label) Wrap(label,chars)).ToArray(),height=440+wrapped.Max(Function(label) label.Split(ChrW(10)).Length)*12
            If width>6000 OrElse height>6000 Then Return unavailable("Cochran variance plot exceeds 6000-point dimensions; no truncation.")
            Return New CochranVarianceSpec(source,wrapped,New ChartAxisScaleResult(0,scale.Max,scale.Scale),width,height,"")
        End Function
        Private Shared Function Wrap(label As String,limit As Integer) As String
            Dim pieces As New List(Of String),start=0
            While start<label.Length
                Dim count=Math.Min(limit,label.Length-start)
                If start+count<label.Length AndAlso Char.IsHighSurrogate(label(start+count-1)) Then count+=1
                pieces.Add(label.Substring(start,count)) : start+=count
            End While
            Return String.Join(vbLf,pieces)
        End Function
        Public Function ToSvg() As String
            If Not Available Then Throw New InvalidOperationException(Diagnostic)
            Dim ns=XNamespace.Get("http://www.w3.org/2000/svg"),root As New XElement(ns+"svg",New XAttribute("viewBox",$"0 0 {Width} {Height}"),New XAttribute("role","img")),left=90.0,right=Width-30,bottom=Height-100-_labels.Max(Function(s) s.Split(ChrW(10)).Length)*12,top=80.0
            root.Add(New XAttribute("aria-label",Title),New XAttribute("font-family","sans-serif"),New XAttribute("font-size",10))
            root.Add(New XElement(ns+"title",Title & "; portable illustration, not a native screenshot"),New XElement(ns+"desc",AccessibleDescription()))
            root.Add(New XAttribute("data-source",Source.SourceIdentity))
            Dim y As Func(Of Double,Double)=Function(v) bottom-v/Scale.Max*(bottom-top)
            For i=0 To Source.Groups.Count-1
                Dim row=Source.Groups(i),x=left+(i+.5)*(right-left)/Source.Groups.Count
                root.Add(New XElement(ns+"circle",New XAttribute("data-id",row.Id),New XAttribute("data-variance",row.Variance),New XAttribute("data-maximum",row.IsObservedMaximum),New XAttribute("data-flagged",row.IsFlagged),New XAttribute("cx",x),New XAttribute("cy",y(row.Variance)),New XAttribute("r",3.5),New XAttribute("fill",If(row.IsFlagged,"#c00000","#1f4e79"))))
                If row.IsObservedMaximum Then
                    Dim py=y(row.Variance),marker As XElement
                    If row.IsFlagged Then
                        marker=New XElement(ns+"path",New XAttribute("d",String.Format(CultureInfo.InvariantCulture,"M {0} {1} L {2} {3} L {0} {4} L {5} {3} Z",x,py-5,x+5,py,py+5,x-5)))
                    Else
                        marker=New XElement(ns+"rect",New XAttribute("x",x-5),New XAttribute("y",py-5),New XAttribute("width",10),New XAttribute("height",10))
                    End If
                    marker.Add(New XAttribute("data-role",If(row.IsFlagged,"flagged","observed-maximum")),New XAttribute("fill",If(row.IsFlagged,"#c00000","#1f4e79")))
                    root.Add(marker,New XElement(ns+"text",New XAttribute("x",x),New XAttribute("y",py-9),New XAttribute("text-anchor","middle"),New XAttribute("font-size",9),If(row.IsFlagged,"FLAG","max")))
                End If
                Dim label As New XElement(ns+"text",New XAttribute("x",x),New XAttribute("y",bottom+18),New XAttribute("text-anchor","middle"))
                For Each part In _labels(i).Split(ChrW(10))
                    label.Add(New XElement(ns+"tspan",New XAttribute("x",x),New XAttribute("dy",12),part))
                Next
                root.Add(label)
            Next
            For Each role In {"overall","critical"}
                Dim value=If(role="overall",Source.OverallVariance,Source.CriticalVariance)
                root.Add(New XElement(ns+"line",New XAttribute("data-role",role),New XAttribute("data-value",value),New XAttribute("x1",left),New XAttribute("x2",right),New XAttribute("y1",y(value)),New XAttribute("y2",y(value)),New XAttribute("stroke",If(role="overall","#888888","#b06020")),New XAttribute("stroke-dasharray",If(role="overall","none","6 4"))))
            Next
            For i=0 To 4
                Dim v=Scale.Max*i/4
                root.Add(New XElement(ns+"text",New XAttribute("x",left-8),New XAttribute("y",y(v)),New XAttribute("text-anchor","end"),v.ToString("G5",CultureInfo.InvariantCulture)))
            Next
            root.Add(New XElement(ns+"text",New XAttribute("x",left),New XAttribute("y",20),"Cochran C: sample variances (squared units); marker only"),New XElement(ns+"text",New XAttribute("x",left),New XAttribute("y",40),"Solid: Overall sample variance (N-1); descriptive"),New XElement(ns+"text",New XAttribute("x",left),New XAttribute("y",60),"Dashed: " & CriticalLabel),New XElement(ns+"text",New XAttribute("x",left),New XAttribute("y",Height-30),"Circle: other; square/max: observed maximum; diamond/FLAG: flagged"))
            Return root.ToString()
        End Function
    End Class
