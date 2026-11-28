Option Strict On
Imports System
Imports System.Globalization
Imports System.Xml.Linq
Namespace ExcelCommon
    Public NotInheritable Class MannWhitneyRankSvg59
        Private Sub New()
        End Sub
        Public Shared Function Build(spec As MannWhitneyRankHistogram59) As String
            If spec Is Nothing OrElse Not spec.Available Then Throw New ArgumentException("Available completed ranks required.")
            Dim ns=XNamespace.Get("http://www.w3.org/2000/svg"),w=Math.Max(720,100+26*spec.Categories.Count),h=440
            Dim root As New XElement(ns+"svg",New XAttribute("viewBox",$"0 0 {w} {h}"),New XAttribute("role","img"))
            root.Add(New XElement(ns+"title","Portable illustration: Mann–Whitney comparative pooled-rank histogram (vertical)"))
            root.Add(New XElement(ns+"line",New XAttribute("x1",70),New XAttribute("x2",w-30),New XAttribute("y1",200),New XAttribute("y2",200),New XAttribute("stroke","gray")))
            For Each percent In New Integer(){-100,-50,0,50,100}
                root.Add(New XElement(ns+"text",New XAttribute("x",60),New XAttribute("y",200-percent*1.4),New XAttribute("text-anchor","end"),Math.Abs(percent).ToString(CultureInfo.InvariantCulture)))
            Next
            Dim band=(w-100.0)/spec.Categories.Count
            For j=0 To 1
                Dim series=spec.Series(j),values=series.PerGroupPercent
                For i=0 To values.Length-1
                    Dim height=values(i)*1.4,x=70+(i+.1)*band,y=If(j=0,200-height,200)
                    root.Add(New XElement(ns+"rect",New XAttribute("data-id",series.Id),New XAttribute("data-rank",spec.Categories(i)),New XAttribute("data-count",series.Counts(i)),New XAttribute("data-percent",values(i)),New XAttribute("x",x),New XAttribute("y",y),New XAttribute("width",band*.8),New XAttribute("height",height),New XAttribute("fill",If(j=0,"#1f77b4","#ff7f0e"))))
                Next
                root.Add(New XElement(ns+"text",New XAttribute("x",70),New XAttribute("y",25+j*20),series.Name & If(j=0," — up"," — down")))
            Next
            For i=0 To spec.Categories.Count-1
                root.Add(New XElement(ns+"text",New XAttribute("x",70+(i+.5)*band),New XAttribute("y",365),New XAttribute("text-anchor","middle"),spec.Categories(i).ToString("G",CultureInfo.InvariantCulture)))
            Next
            root.Add(New XElement(ns+"text",New XAttribute("x",70),New XAttribute("y",405),"Pooled midrank; within-group percentage (presentation sign only). Portable rendering."))
            Return root.ToString()
        End Function
    End Class
End Namespace
