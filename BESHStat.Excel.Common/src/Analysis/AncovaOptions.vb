Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq

Public Enum AncovaDesign
    OneWay = 0
    Crossed = 1
    Additive = 2
End Enum

Public Enum AncovaAdjustment
    Holm = 0
    Bonferroni = 1
    Unadjusted = 2
End Enum

<Flags>
Public Enum AncovaOutput
    None = 0
    MarginalComparisons = 1
    SimpleComparisons = 2
    CellComparisons = 4
    SlopeComparisons = 8
    JohnsonNeyman = 16
    Coefficients = 32
    Residuals = 64
    MeansChart = 128
    FitChart = 256
    ResidualChart = 512
End Enum

Public NotInheritable Class AncovaOptions
    Inherits SpreadsheetAnalysisOptions

    Public Sub New(Optional response As Integer = -1, Optional factorA As Integer = -1,
                   Optional covariates As IEnumerable(Of Integer) = Nothing, Optional factorB As Integer = -1,
                   Optional design As AncovaDesign = AncovaDesign.OneWay, Optional heterogeneous As Boolean = False,
                   Optional hasHeadings As Boolean = True, Optional skipIncomplete As Boolean = True,
                   Optional reference As IEnumerable(Of Double?) = Nothing, Optional rowLabel As Integer = -1,
                   Optional alpha As Double = 0.05, Optional ss As LinearModelSumOfSquares = LinearModelSumOfSquares.TypeIII,
                   Optional adjustment As AncovaAdjustment = AncovaAdjustment.Holm,
                   Optional output As AncovaOutput = AncovaOutput.None, Optional numericCulture As String = "en-US",
                   Optional plotCovariate As Integer = 0, Optional reportCulture As String = "en-US")
        Me.Response = response
        Me.FactorA = factorA
        Me.Covariates = Array.AsReadOnly(If(covariates, Enumerable.Empty(Of Integer)()).ToArray())
        Me.Design = design
        Me.FactorB = If(design = AncovaDesign.OneWay, -1, factorB)
        Me.Heterogeneous = heterogeneous
        Me.HasHeadings = hasHeadings
        Me.SkipIncomplete = skipIncomplete
        Me.Reference = Array.AsReadOnly(If(reference, Enumerable.Repeat(Of Double?)(Nothing, Me.Covariates.Count)).ToArray())
        Me.RowLabel = rowLabel
        Me.Alpha = alpha
        Me.SS = ss
        Me.Adjustment = adjustment
        Me.Output = If(design = AncovaDesign.OneWay,
            output And Not (AncovaOutput.SimpleComparisons Or AncovaOutput.CellComparisons), output)
        Me.NumericCulture = numericCulture
        Me.PlotCovariate = plotCovariate
        Me.ReportCulture = reportCulture
    End Sub

    Public ReadOnly Property Response As Integer
    Public ReadOnly Property FactorA As Integer
    Public ReadOnly Property FactorB As Integer
    Public ReadOnly Property Covariates As IReadOnlyList(Of Integer)
    Public ReadOnly Property Design As AncovaDesign
    Public ReadOnly Property Heterogeneous As Boolean
    Public ReadOnly Property HasHeadings As Boolean
    Public ReadOnly Property SkipIncomplete As Boolean
    Public ReadOnly Property Reference As IReadOnlyList(Of Double?)
    Public ReadOnly Property RowLabel As Integer
    Public ReadOnly Property Alpha As Double
    Public ReadOnly Property SS As LinearModelSumOfSquares
    Public ReadOnly Property Adjustment As AncovaAdjustment
    Public ReadOnly Property Output As AncovaOutput
    Public ReadOnly Property NumericCulture As String
    Public ReadOnly Property PlotCovariate As Integer
    Public ReadOnly Property ReportCulture As String

    ''' <summary>Reads ungrouped numeric text in the worksheet locale, including in browser workers.</summary>
    Public Shared Function ParseNumber(text As String, culture As String) As Double?
        Dim format As IFormatProvider = CultureInfo.GetCultureInfo(culture)
        If culture.Equals("sk", StringComparison.OrdinalIgnoreCase) OrElse culture.StartsWith("sk-", StringComparison.OrdinalIgnoreCase) Then
            ' The browser can load a reduced ICU data file chosen by its own locale.
            ' Excel's Slovak decimal separator remains a comma in that context.
            format = New NumberFormatInfo With {.NumberDecimalSeparator = ","}
        End If
        Dim number As Double
        If Double.TryParse(text, NumberStyles.Float, format, number) AndAlso
            Not Double.IsNaN(number) AndAlso Not Double.IsInfinity(number) Then Return number
        Return Nothing
    End Function
End Class
