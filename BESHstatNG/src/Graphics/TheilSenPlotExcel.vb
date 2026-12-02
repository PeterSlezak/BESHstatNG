Option Explicit On
Imports BESHStatNG.Core.nonparametric
Imports BESHStatNG.Excel.Common

Imports System.Runtime.CompilerServices
Imports Microsoft.Office.Interop.Excel

Namespace nonparametric

    ''' <summary>
    ''' Windows-host compatibility extension for the historical <c>TheilSen.AddPlot</c> call pattern.
    ''' The statistical calculation and plot payload live in BESHStat.Core; all Excel Interop remains here.
    ''' </summary>
    Public Module TheilSenPlotExcelCompatibility

        <Extension()>
        Public Sub AddPlot(analysis As TheilSen, ws As Worksheet)
            If analysis Is Nothing Then Throw New ArgumentNullException(NameOf(analysis))
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))

            Dim plotData As TheilSenPlotData = analysis.GetPlotData()
            Dim shape As Shape=Nothing, ch As Chart=Nothing
            AgreementPlotExcelCompatibility.RenderOwnedReferences(Function()
                ch=graphics.GeneralScatterPlotOwned(plotData.XValues,plotData.YValues,plotData.YName,plotData.XName,ws,shape)
                Return shape
            End Function,Sub(owned)
                With ch
                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(2)
                        .XValues={plotData.MinX,plotData.MaxX}
                        .Values={plotData.FittedYAtMinX,plotData.FittedYAtMaxX}
                        .Name="Nonparametric Fit"
                        .MarkerStyle=-4142 : .Border.Color=RGB(255,0,0)
                        .Format.Line.Visible=True : .Format.Line.Weight=1.5
                    End With
                End With
                AgreementPlotExcelCompatibility.ApplyTitles(ch,"Theil-Sen nonparametric regression plot",plotData.XName,plotData.YName)
                AgreementPlotExcelCompatibility.ApplyReferenceSemantics(ch,2,{"Nonparametric Fit"},AgreementPlotPolicy.DescribeRegression("Theil-Sen nonparametric regression plot",plotData.XName,plotData.YName,False),Sub(value) owned.AlternativeText=value)
            End Sub,Sub(owned) owned.Delete())
        End Sub

    End Module

End Namespace
