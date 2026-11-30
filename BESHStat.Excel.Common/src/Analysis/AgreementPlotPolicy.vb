Option Explicit On
Option Strict On
Option Infer On
Imports System
Imports System.Linq
Imports System.Collections.Generic
Imports BESHStatNG.Core

Public NotInheritable Class AgreementPlotSeries
Private ReadOnly xData As Double(),yData As Double()
Public Sub New(name As String,x As Double(),y As Double())
Me.Name=name:xData=DirectCast(x.Clone(),Double()):yData=DirectCast(y.Clone(),Double())
End Sub
Public ReadOnly Property Name As String
Public ReadOnly Property XValues As Double()
Get
Return DirectCast(xData.Clone(),Double())
End Get
End Property
Public ReadOnly Property YValues As Double()
Get
Return DirectCast(yData.Clone(),Double())
End Get
End Property
End Class
Public Module AgreementPlotPolicy
Public Function Regression(minimum As Double,maximum As Double,intercept As Double,slope As Double) As IReadOnlyList(Of AgreementPlotSeries)
Dim fit=ChartReferenceSeries.Affine(minimum,maximum,intercept,slope),identity=ChartReferenceSeries.Identity(minimum,maximum)
Return Array.AsReadOnly(New AgreementPlotSeries(){New AgreementPlotSeries("Regression line",identity.XValues,fit.YValues),New AgreementPlotSeries("Unity line (y = x)",identity.XValues,identity.XValues)})
End Function
Public Function Identity(minimum As Double,maximum As Double) As IReadOnlyList(Of AgreementPlotSeries)
Dim line=ChartReferenceSeries.Identity(minimum,maximum)
Return Array.AsReadOnly(New AgreementPlotSeries(){New AgreementPlotSeries("Identity",line.XValues,line.XValues)})
End Function
Public Function Bland(x As Double(),bias As Double,lower As Double,upper As Double,show As Boolean,sx As Double(),sy As Double()) As IReadOnlyList(Of AgreementPlotSeries)
Dim span=Global.BESHStatNG.Excel.Common.ChartPreparation.AgreementSeries.AgreementSeriesPreparation.BaseSpan(x)
Dim result As New List(Of AgreementPlotSeries)
Dim values As Double()={bias,lower,upper},names As String()={"Bias","Lower LoA","Upper LoA"}
For i As Integer=0 To 2
Dim line=ChartReferenceSeries.Horizontal(span.Min,span.Max,values(i))
result.Add(New AgreementPlotSeries(names(i),line.XValues,line.YValues))
Next
If show AndAlso sx IsNot Nothing AndAlso sy IsNot Nothing Then result.Add(New AgreementPlotSeries("Subject means",sx,sy))
Return result.AsReadOnly()
End Function
End Module
