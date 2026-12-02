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
Public Function ReferenceLabel(name As String) As String
Select Case name
Case "Lower LoA":Return "Lower limit of agreement"
Case "Upper LoA":Return "Upper limit of agreement"
Case "Identity":Return "Identity reference (y = x)"
Case Else:Return name
End Select
End Function
Public Function DisplayTitle(title As String,knownFamily As String) As String
Return If(String.IsNullOrWhiteSpace(title),knownFamily,title)
End Function
Public Function DescribeRegression(title As String,xQuantity As String,yQuantity As String,Optional identityReference As Boolean=True) As String
Return ChartSemanticDescription.Create(DisplayTitle(title,"Method comparison regression"),xQuantity,yQuantity,"Observed paired data and stored point-fit regression line. " & If(identityReference,"The unity/identity y = x line is a descriptive agreement reference, not a significance threshold. ","") & "No confidence interval or confidence band is plotted. See the accompanying report for coefficient inference.")
End Function
Public Function DescribeIdentity(title As String,xQuantity As String,yQuantity As String) As String
Return ChartSemanticDescription.Create(DisplayTitle(title,"Lin concordance plot"),xQuantity,yQuantity,"Observed paired data with common axis limits and identity reference y = x. The reference is not a significance threshold; no confidence band is plotted. See the accompanying concordance report for inference.")
End Function
Public Function DescribeBland(title As String,xQuantity As String,yQuantity As String,result As Global.BESHStatNG.Core.Agreement.BlandAltmanResult) As String
If result Is Nothing OrElse result.BiasCI Is Nothing Then Throw New ArgumentException("A stored Bland-Altman result is required.")
Return ChartSemanticDescription.Create(DisplayTitle(title,"Bland-Altman agreement"),xQuantity,yQuantity,"Bias and lower/upper limits of agreement are stored estimates; limits are bias +/- 1.96 SD of analyzed differences (within-subject SD when the owning repeated model uses it), not confidence intervals. Confidence intervals around these estimates are in the table; their captured alpha = " & result.BiasCI.alpha.ToString("R",Globalization.CultureInfo.InvariantCulture) & ". No confidence band or decision threshold is plotted.",result.Notes,{"Bias","Lower limit of agreement","Upper limit of agreement"})
End Function
End Module
