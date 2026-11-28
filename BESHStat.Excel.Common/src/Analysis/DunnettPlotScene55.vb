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
    ''' <summary>Immutable measured vector instruction. Text uses X2/Y2 as box width/height;
    ''' lines use endpoint coordinates and markers use their exact center.</summary>
    Public NotInheritable Class DunnettPrimitive55
        Public Sub New(id As String, kind As String, role As String, x As Double, y As Double, x2 As Double, y2 As Double,
                       Optional text As String = "", Optional dashed As Boolean = False, Optional filled As Boolean = False)
            Me.Id=id : Me.Kind=kind : Me.Role=role : Me.X=x : Me.Y=y : Me.X2=x2 : Me.Y2=y2
            Me.Text=text : Me.Dashed=dashed : Me.Filled=filled
        End Sub
        Public ReadOnly Property Id As String
        Public ReadOnly Property Kind As String
        Public ReadOnly Property Role As String
        Public ReadOnly Property X As Double
        Public ReadOnly Property Y As Double
        Public ReadOnly Property X2 As Double
        Public ReadOnly Property Y2 As Double
        Public ReadOnly Property Text As String
        Public ReadOnly Property Dashed As Boolean
        Public ReadOnly Property Filled As Boolean
        ''' <summary>Alignment is derived from the measured text role; constructor ABI and boxes are unchanged.</summary>
        Public ReadOnly Property CenterText As Boolean
            Get
                Return Role="tick" OrElse Role="zero-label" OrElse Role="axis-label"
            End Get
        End Property
        Public ReadOnly Property FontSize As Double
            Get
                Return If(Role="title",16.0,If(Role="treatment-label" OrElse Role="axis-label",12.0,11.0))
            End Get
        End Property
        Public ReadOnly Property Stroke As String
            Get
                Return If(Role="grid", "#e2e5e9", If(Role="zero", "#777777", "#243447"))
            End Get
        End Property
        Public ReadOnly Property Weight As Double
            Get
                Return If(Role="grid",0.7,If(Role="interval" OrElse Role="marker",1.6,1.0))
            End Get
        End Property
    End Class

    ''' <summary>One scene consumes exactly the report's stored inference. No probabilities,
    ''' critical values, decisions or CI endpoints are recalculated here. Portable and initial
    ''' Excel limits: 20 contrasts, labels <=240 UTF-16 units and 6000x6000 points.</summary>
    Public NotInheritable Class DunnettPlotScene55
        Private primitivesData As DunnettPrimitive55() = {}
        Private Sub New(source As DunnettResult53)
            Me.Source=source
        End Sub
        Public ReadOnly Property Source As DunnettResult53
        Public Property Diagnostic As String
            Get
                Return diagnosticValue
            End Get
            Private Set(value As String)
                diagnosticValue=value
            End Set
        End Property
        Private diagnosticValue As String = ""
        Public ReadOnly Property Available As Boolean
            Get
                Return Diagnostic="" AndAlso primitivesData.Length>0
            End Get
        End Property
        Public Property Width As Double
            Get
                Return widthValue
            End Get
            Private Set(value As Double)
                widthValue=value
            End Set
        End Property
        Private widthValue As Double
        Public Property Height As Double
            Get
                Return heightValue
            End Get
            Private Set(value As Double)
                heightValue=value
            End Set
        End Property
        Private heightValue As Double
        Public Property PlotLeft As Double
            Get
                Return leftValue
            End Get
            Private Set(value As Double)
                leftValue=value
            End Set
        End Property
        Private leftValue As Double
        Public Property PlotWidth As Double
            Get
                Return plotWidthValue
            End Get
            Private Set(value As Double)
                plotWidthValue=value
            End Set
        End Property
        Private plotWidthValue As Double
        Public Property DomainMinimum As Double
            Get
                Return minimumValue
            End Get
            Private Set(value As Double)
                minimumValue=value
            End Set
        End Property
        Private minimumValue As Double
        Public Property DomainMaximum As Double
            Get
                Return maximumValue
            End Get
            Private Set(value As Double)
                maximumValue=value
            End Set
        End Property
        Private maximumValue As Double
        Private scale As Double, normalizedMin As Double, normalizedMax As Double
        Public ReadOnly Property Primitives As DunnettPrimitive55()
            Get
                Return CType(primitivesData.Clone(),DunnettPrimitive55())
            End Get
        End Property
        Public Function X(value As Double) As Double
            If Not Available OrElse Not Dunnett53.Finite(value) Then Throw New ArgumentException("A finite value and available scene are required.")
            Return PlotLeft+(value/scale-normalizedMin)/(normalizedMax-normalizedMin)*PlotWidth
        End Function
        Public Shared Function Build(source As DunnettResult53, Optional width As Double=0, Optional height As Double=0) As DunnettPlotScene55
            Dim scene As New DunnettPlotScene55(source)
            If source Is Nothing OrElse Not source.Available Then
                scene.Diagnostic="DUNNETT_CHART_INFERENCE: " & If(source Is Nothing,"No inference.",source.Diagnostic)
                Return scene
            End If
            Dim rows=source.Comparisons
            Dim labels=rows.Select(Function(r) If(r.Group.Label,"") & " [" & r.Group.Id & "]").ToArray()
            Dim controlDisplay=If(source.Control.Label,"") & " [" & source.Control.Id & "]"
            Try
                For Each label In labels.Concat({controlDisplay})
                    System.Xml.XmlConvert.VerifyXmlChars(label)
                Next
            Catch ex As System.Xml.XmlException
                scene.Diagnostic="DUNNETT_CHART_LABEL: invalid Unicode/XML characters cannot be represented."
                Return scene
            End Try
            If labels.Concat({controlDisplay}).Any(Function(s) s.Any(Function(ch) Char.IsControl(ch))) Then
                scene.Diagnostic="DUNNETT_CHART_LABEL: multiline/control characters cannot be represented in a single readable row."
                Return scene
            End If
            If rows.Length>20 OrElse labels.Any(Function(s) s.Length>240) OrElse controlDisplay.Length>240 Then
                scene.Diagnostic="DUNNETT_CHART_LIMIT: at most 20 contrasts and labels of 240 UTF-16 units are supported."
                Return scene
            End If
            scene.PlotLeft=Math.Max(170,labels.Max(Function(s) s.Length)*14.0+32)
            Dim minWidth=Math.Max(scene.PlotLeft+720,controlDisplay.Length*14.0+120)
            Dim minHeight=rows.Length*34.0+190
            scene.Width=If(width=0,minWidth,width) : scene.Height=If(height=0,minHeight,height)
            If Not Dunnett53.Finite(scene.Width) OrElse Not Dunnett53.Finite(scene.Height) OrElse scene.Width<minWidth OrElse scene.Height<minHeight OrElse scene.Width>6000 OrElse scene.Height>6000 Then
                scene.Diagnostic="DUNNETT_CHART_SIZE: readable dimensions through 6000x6000 points are required."
                Return scene
            End If
            Dim endpoints=rows.SelectMany(Function(r) New Double(){r.Lower,r.Difference,r.Upper}).Concat({0.0}).ToArray()
            If endpoints.Any(Function(v) Not Dunnett53.Finite(v)) Then
                scene.Diagnostic="DUNNETT_CHART_SCALE: nonfinite stored endpoint."
                Return scene
            End If
            scene.scale=endpoints.Max(Function(v) Math.Abs(v))
            If scene.scale<=0 Then
                scene.Diagnostic="DUNNETT_CHART_SCALE: no representable interval extent."
                Return scene
            End If
            Dim lower=endpoints.Min()/scene.scale, upper=endpoints.Max()/scene.scale, span=upper-lower
            scene.normalizedMin=lower-0.06*span : scene.normalizedMax=upper+0.06*span
            scene.DomainMinimum=scene.normalizedMin*scene.scale : scene.DomainMaximum=scene.normalizedMax*scene.scale
            scene.PlotWidth=scene.Width-scene.PlotLeft-165
            If Not Dunnett53.Finite(scene.DomainMinimum) OrElse Not Dunnett53.Finite(scene.DomainMaximum) OrElse scene.DomainMaximum<=scene.DomainMinimum Then
                scene.Diagnostic="DUNNETT_CHART_SCALE: axis margins are not representable; inference/tables remain available."
                Return scene
            End If
            Dim items As New List(Of DunnettPrimitive55), inv=CultureInfo.InvariantCulture
            Dim addText As Action(Of String,String,Double,Double,Double,Double,String)=Sub(id,role,x,y,w,h,text) items.Add(New DunnettPrimitive55(id,"text",role,x,y,w,h,text))
            addText("title","title",24,12,scene.Width-48,26,"Two-sided Dunnett simultaneous " & ((1-source.Alpha)*100).ToString("G8",inv) & "% confidence intervals")
            addText("control","subtitle",24,44,scene.Width-48,22,"Control: " & If(source.Control.Label,"") & " [" & source.Control.Id & "]")
            addText("family","subtitle",24,66,scene.Width-48,20,"Single-step; all " & rows.Length.ToString(inv) & " treatments; pooled df=" & source.DegreesOfFreedom.ToString("G12",inv) & "; alpha=" & source.Alpha.ToString("G8",inv))
            Dim rowTop=112.0, rowBottom=scene.Height-100
            Dim transform As Func(Of Double,Double)=Function(v) scene.PlotLeft+(v/scene.scale-scene.normalizedMin)/(scene.normalizedMax-scene.normalizedMin)*scene.PlotWidth
            Dim zero=transform(0)
            For i=0 To 4
                Dim normalized=scene.normalizedMin+(scene.normalizedMax-scene.normalizedMin)*i/4
                Dim value=normalized*scene.scale, x=scene.PlotLeft+scene.PlotWidth*i/4
                items.Add(New DunnettPrimitive55("grid:" & i.ToString(inv),"line","grid",x,rowTop-15,x,rowBottom+15))
                If Math.Abs(x-zero)>55 Then addText("tick:" & i.ToString(inv),"tick",x-50,rowBottom+22,100,18,value.ToString("G5",inv))
            Next
            items.Add(New DunnettPrimitive55("zero","line","zero",zero,rowTop-15,zero,rowBottom+15,"Zero difference",True))
            addText("zero-label","zero-label",zero-40,rowBottom+22,80,18,"0 (null)")
            For i=0 To rows.Length-1
                Dim row=rows(i), y=If(rows.Length=1,(rowTop+rowBottom)/2,rowTop+(rowBottom-rowTop)*i/(rows.Length-1))
                Dim id=row.Group.Id, xl=transform(row.Lower), xu=transform(row.Upper), xm=transform(row.Difference)
                Dim alt=labels(i) & "; difference=" & row.Difference.ToString("R",inv) & "; simultaneous lower=" & row.Lower.ToString("R",inv) & "; upper=" & row.Upper.ToString("R",inv) & "; " & If(row.Reject,"Reject","Do not reject") & "; " & row.Diagnostic
                addText("label:" & id,"treatment-label",20,y-10,scene.PlotLeft-36,24,labels(i))
                items.Add(New DunnettPrimitive55("interval:" & id,"line","interval",xl,y,xu,y,alt))
                items.Add(New DunnettPrimitive55("lower:" & id,"line","endcap",xl,y-5,xl,y+5,alt))
                items.Add(New DunnettPrimitive55("upper:" & id,"line","endcap",xu,y-5,xu,y+5,alt))
                items.Add(New DunnettPrimitive55("marker:" & id,If(row.Reject,"square","circle"),"marker",xm,y,5,5,alt,filled:=row.Reject))
                addText("decision:" & id,"decision",scene.PlotLeft+scene.PlotWidth+15,y-10,145,24,If(row.Reject,"Reject","Do not reject") & If(row.BoundaryUnresolved," *",""))
            Next
            items.Add(New DunnettPrimitive55("axis","line","axis",scene.PlotLeft,rowBottom+15,scene.PlotLeft+scene.PlotWidth,rowBottom+15))
            addText("axis-label","axis-label",scene.PlotLeft,rowBottom+44,scene.PlotWidth,22,"Treatment minus control (original measurement units)")
            addText("legend","legend",24,scene.Height-30,scene.Width-48,22,"Filled square: reject; open circle: do not reject. * Numerical boundary unresolved. Non-rejection is not equivalence.")
            Dim invalid=items.Any(Function(p) New Double(){p.X,p.Y,p.X2,p.Y2}.Any(Function(v) Not Dunnett53.Finite(v)) OrElse p.X<0 OrElse p.Y<0)
            If invalid Then
                scene.Diagnostic="DUNNETT_CHART_GEOMETRY: nonrepresentable primitive."
                Return scene
            End If
            scene.primitivesData=items.ToArray()
            Return scene
        End Function
        Public Function ToSvg() As String
            If Not Available Then Throw New InvalidOperationException(Diagnostic)
            Dim svg As New StringBuilder, inv=CultureInfo.InvariantCulture
            Dim f As Func(Of Double,String)=Function(v) v.ToString("R",inv)
            Dim esc As Func(Of String,String)=Function(s) SecurityElement.Escape(If(s,""))
            svg.Append("<svg xmlns=""http://www.w3.org/2000/svg"" viewBox=""0 0 ").Append(f(Width)).Append(" ").Append(f(Height)).AppendLine(""" role=""img"">")
            svg.AppendLine("<title>Portable rendering: two-sided Dunnett simultaneous confidence intervals</title><rect width=""100%"" height=""100%"" fill=""white""/>")
            For Each p In primitivesData
                svg.Append("<g id=""").Append(esc(p.Id)).Append(""" data-role=""").Append(p.Role).Append("""><title>").Append(esc(p.Text)).Append("</title>")
                If p.Kind="text" Then
                    svg.Append("<text x=""").Append(f(If(p.CenterText,p.X+p.X2/2,p.X))).Append(""" y=""").Append(f(p.Y+p.FontSize)).Append(""" text-anchor=""").Append(If(p.CenterText,"middle","start")).Append(""" font-family=""Arial,sans-serif"" font-size=""").Append(f(p.FontSize)).Append(""" fill=""#243447""" & If(p.Role="title"," font-weight=""bold""","") & ">").Append(esc(p.Text)).Append("</text>")
                ElseIf p.Kind="line" Then
                    svg.Append("<line x1=""").Append(f(p.X)).Append(""" y1=""").Append(f(p.Y)).Append(""" x2=""").Append(f(p.X2)).Append(""" y2=""").Append(f(p.Y2)).Append(""" stroke=""").Append(p.Stroke).Append(""" stroke-width=""").Append(f(p.Weight)).Append("""" & If(p.Dashed," stroke-dasharray=""5 4""","") & "/>")
                Else
                    If p.Kind="square" Then
                        svg.Append("<rect x=""").Append(f(p.X-5)).Append(""" y=""").Append(f(p.Y-5)).Append(""" width=""10"" height=""10""")
                    Else
                        svg.Append("<circle cx=""").Append(f(p.X)).Append(""" cy=""").Append(f(p.Y)).Append(""" r=""5""")
                    End If
                    svg.Append(" stroke=""#243447"" stroke-width=""1.6"" fill=""").Append(If(p.Filled,"#243447","white")).Append("""/>")
                End If
                svg.AppendLine("</g>")
            Next
            Return svg.Append("</svg>").ToString()
        End Function
    End Class
End Namespace
