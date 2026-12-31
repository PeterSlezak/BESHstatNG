Option Explicit On
Option Strict On

Imports BESHStatNG.Core.StatisticalProcessControl

Public NotInheritable Class SpcChartText
    Private Sub New()
    End Sub

    Public Shared Function Caption(chart As SpcChartType, slovak As Boolean) As String
        Select Case chart
            Case SpcChartType.Individuals : Return Caption(SpcPanelType.IndividualValue, slovak)
            Case SpcChartType.MovingRange : Return Caption(SpcPanelType.MovingRange, slovak)
            Case SpcChartType.IndividualsMovingRange : Return "I–MR"
            Case SpcChartType.XBar : Return "X̄"
            Case SpcChartType.SubgroupRange : Return Caption(SpcPanelType.SubgroupRange, slovak)
            Case SpcChartType.SubgroupStandardDeviation : Return Caption(SpcPanelType.SubgroupStandardDeviation, slovak)
            Case SpcChartType.XBarR : Return "X̄–R"
            Case SpcChartType.XBarS : Return "X̄–S"
            Case SpcChartType.PChart : Return "p"
            Case SpcChartType.NpChart : Return "np"
            Case SpcChartType.CChart : Return "c"
            Case SpcChartType.UChart : Return "u"
            Case SpcChartType.Cusum : Return "CUSUM"
            Case SpcChartType.Ewma : Return "EWMA"
            Case SpcChartType.MovingAverage : Return Caption(SpcPanelType.MovingAverage, slovak)
            Case SpcChartType.HotellingT2 : Return "Hotelling T²"
            Case SpcChartType.GeneralizedVariance : Return Caption(SpcPanelType.GeneralizedVariance, slovak)
            Case SpcChartType.PcaT2 : Return "PCA T²"
            Case SpcChartType.PcaQ : Return "PCA Q"
            Case SpcChartType.Mewma : Return "MEWMA"
            Case SpcChartType.Mcusum : Return "MCUSUM (Crosier)"
            Case Else : Return chart.ToString()
        End Select
    End Function

    Public Shared Function Caption(panel As SpcPanelType, slovak As Boolean) As String
        Select Case panel
            Case SpcPanelType.IndividualValue : Return If(slovak, "Jednotlivé hodnoty (I)", "Individuals (I)")
            Case SpcPanelType.MovingRange : Return If(slovak, "Kĺzavé rozpätie (MR)", "Moving range (MR)")
            Case SpcPanelType.SubgroupMean : Return If(slovak, "Priemer podskupiny (X̄)", "Subgroup mean (X̄)")
            Case SpcPanelType.SubgroupRange : Return If(slovak, "Rozpätie podskupiny (R)", "Subgroup range (R)")
            Case SpcPanelType.SubgroupStandardDeviation : Return If(slovak, "Smerodajná odchýlka podskupiny (S)", "Subgroup standard deviation (S)")
            Case SpcPanelType.Proportion : Return If(slovak, "Podiel nezhodných jednotiek (p)", "Fraction nonconforming (p)")
            Case SpcPanelType.NumberNonconforming : Return If(slovak, "Počet nezhodných jednotiek (np)", "Nonconforming units (np)")
            Case SpcPanelType.DefectCount : Return If(slovak, "Počet nezhôd (c)", "Defect count (c)")
            Case SpcPanelType.DefectRate : Return If(slovak, "Miera nezhôd (u)", "Defect rate (u)")
            Case SpcPanelType.UpperCusum : Return If(slovak, "Horný CUSUM", "Upper CUSUM")
            Case SpcPanelType.LowerCusum : Return If(slovak, "Dolný CUSUM", "Lower CUSUM")
            Case SpcPanelType.Ewma : Return "EWMA"
            Case SpcPanelType.MovingAverage : Return If(slovak, "Kĺzavý priemer", "Moving average")
            Case SpcPanelType.HotellingT2 : Return "Hotelling T²"
            Case SpcPanelType.GeneralizedVariance : Return If(slovak, "Zovšeobecnený rozptyl", "Generalized variance")
            Case SpcPanelType.PcaT2 : Return "PCA T²"
            Case SpcPanelType.PcaQ : Return "PCA Q"
            Case SpcPanelType.Mewma : Return "MEWMA"
            Case SpcPanelType.Mcusum : Return "MCUSUM"
            Case Else : Return panel.ToString()
        End Select
    End Function
End Class
