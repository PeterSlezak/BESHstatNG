Imports System
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Namespace graphics


    ''' <summary>
    ''' Creates a symmetry plot (Lovie plot) for assessing whether a univariate
    ''' distribution is symmetric about its median.
    ''' 
    ''' A symmetry plot compares:
    ''' <list type="bullet">
    '''   <item><description>**[Upper distance to median](guide://action?prefill=Tell%20me%20more%20about%3A%20Upper%20distance%20to%20median)**: Y(n−i+1) − median</description></item>
    '''   <item><description>**[Lower distance to median](guide://action?prefill=Tell%20me%20more%20about%3A%20Lower%20distance%20to%20median)**: median − Y(i)</description></item>
    ''' </list>
    ''' for i = 1 … ⌊n/2⌋, where Y is the sorted data.
    ''' 
    ''' Interpretation:
    ''' <list type="bullet">
    '''   <item><description>Points lying close to the **[45° reference line](guide://action?prefill=Tell%20me%20more%20about%3A%2045%C2%B0%20reference%20line)** indicate symmetry.</description></item>
    '''   <item><description>Points **above** the line suggest **left‑skewness**.</description></item>
    '''   <item><description>Points **below** the line suggest **right‑skewness**.</description></item>
    ''' </list>
    ''' 
    ''' Reference:
    ''' <para>
    ''' Lovie, S. (2005). “Symmetry Plot.” In *Encyclopedia of Statistics in Behavioral Science*,
    ''' Wiley, Vol. 4, pp. 1989–1990.
    ''' </para>
    ''' 
    ''' External dependencies:
    ''' <list type="bullet">
    '''   <item><description><c>Median</c> — computes sample median</description></item>
    '''   <item><description><c>RoundDown</c> — integer floor</description></item>
    '''   <item><description><c>ChartScaling</c> — axis scaling helper</description></item>
    '''   <item><description>Excel interop (<c>Worksheet</c>, <c>Chart</c>)</description></item>
    ''' </list>
    ''' </summary>
    Public Class SymetryPlot

        ''' <summary>Input data vector.</summary>
        Private pData() As Double

        ''' <summary>Number of observations.</summary>
        Private n As Integer


        ''' <summary>
        ''' Initializes the symmetry‑plot object with the supplied data.
        ''' </summary>
        ''' <param name="data">Numeric vector to be analyzed.</param>
        Sub New(data() As Double)
            Me.pData = data
            Me.n = data.Length
        End Sub

        ''' <summary>
        ''' Generates a symmetry plot in Excel for visually assessing distributional
        ''' symmetry about the sample median.
        ''' 
        ''' Steps:
        ''' <list type="number">
        '''   <item><description>Sorts the data and computes the **[median](guide://action?prefill=Tell%20me%20more%20about%3A%20median)**.</description></item>
        '''   <item><description>Computes absolute distances from the median for values
        '''     above and below it.</description></item>
        '''   <item><description>Pairs the largest upper distances with the largest lower
        '''     distances.</description></item>
        '''   <item><description>Constructs a 45° reference line for comparison.</description></item>
        '''   <item><description>Plots the paired distances in an XY scatter plot.</description></item>
        '''   <item><description>Applies axis scaling using <c>ChartScaling</c>.</description></item>
        ''' </list>
        ''' 
        ''' Interpretation:
        ''' <list type="bullet">
        '''   <item><description>Points near the diagonal → **[symmetric distribution](guide://action?prefill=Tell%20me%20more%20about%3A%20symmetric%20distribution)**</description></item>
        '''   <item><description>Points above diagonal → **left‑skewed**</description></item>
        '''   <item><description>Points below diagonal → **right‑skewed**</description></item>
        ''' </list>
        ''' 
        ''' External dependency:
        ''' <list type="bullet">
        '''   <item><description>Excel interop (<c>Worksheet</c>, <c>Chart</c>)</description></item>
        ''' </list>
        ''' </summary>
        ''' <param name="strTitle">Chart title (typically the variable name).</param>
        ''' <param name="lTop">Optional top coordinate for chart placement.</param>
        ''' <param name="lLeft">Optional left coordinate for chart placement.</param>
        Sub AsymmetryPlot(strTitle As String, Optional lTop As Integer = -1, Optional lLeft As Integer = -1)
            Dim projection = PrepareGeometry()
            RenderSymmetry(projection, strTitle, lTop, lLeft,
                Function(top, left) DirectCast(AppGlobals.app.ActiveSheet, Worksheet).Shapes.AddChart(Left:=left, Top:=top, Width:=300, Height:=270))
        End Sub

        Friend Sub AsymmetryPlotOnWorksheet(ws As Worksheet, strTitle As String, Optional lTop As Integer = -1, Optional lLeft As Integer = -1)
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Dim projection = PrepareGeometry()
            RenderSymmetry(projection, strTitle, lTop, lLeft,
                Function(top, left) ws.Shapes.AddChart(Left:=left, Top:=top, Width:=300, Height:=270))
        End Sub

        Private Function PrepareGeometry() As SymmetrySeriesData
            'Retain the historical caller-array sort and its evaluation timing.
            Dim Medn As Double = Median(Me.pData)
            Array.Sort(Me.pData)
            Return SymmetrySeriesData.FromSorted(Me.pData, Medn)
        End Function

        Friend Shared Sub RenderSymmetry(projection As SymmetrySeriesData, strTitle As String, lTop As Integer, lLeft As Integer,
                                         create As Func(Of Integer, Integer, Object))
            If projection Is Nothing Then Throw New ArgumentNullException(NameOf(projection))
            If create Is Nothing Then Throw New ArgumentNullException(NameOf(create))
            Dim Xs As Double() = projection.XValues
            Dim Ys As Double() = projection.YValues
            Dim Xref As Double() = projection.ReferenceX
            Dim Yref As Double() = projection.ReferenceY
            Dim udPlotAxis As ChartAxisScaleResult = projection.Axis

            If lLeft = -1 Then lLeft = 100
            If lTop = -1 Then lTop = 100
            Dim chartShape As Shape = DirectCast(create(lTop, lLeft),Shape)
            If chartShape Is Nothing Then Throw New InvalidOperationException("Symmetry chart creation returned no owned shape.")
            Try
            With chartShape
                With .Chart
                    .ChartType = XlChartType.xlXYScatter

                    'delete extra series
                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete
                    Loop

                    With .Axes(XlAxisType.xlValue)
                        .MinimumScale = 0
                        .MaximumScale = udPlotAxis.Max
                        .MajorUnit = udPlotAxis.Scale
                        .MajorGridlines.Delete
                    End With
                    .Axes(XlAxisType.xlCategory).MinimumScale = 0
                    .Axes(XlAxisType.xlCategory).MaximumScale = udPlotAxis.Max

                    .SeriesCollection.NewSeries
                    With .SeriesCollection(1)
                        .XValues = Xs
                        .Values = Ys
                        .MarkerStyle = 2
                        .MarkerSize = 3
                        .MarkerForegroundColor = RGB(0, 0, 0)
                        .MarkerBackgroundColor = RGB(0, 0, 0)
                        .Name = "symmetry data"
                    End With

                    'plot reference line
                    .SeriesCollection.NewSeries
                    With .SeriesCollection(2)
                        .XValues = Xref
                        .Values = Yref
                        .MarkerStyle = -4142
                        .Border.Color = RGB(0, 0, 0)
                        .Name = "45° reference line"
                        With .Format.Line
                            .Visible = True
                            .Weight = 1.5
                        End With
                    End With

                    Try
                        .Legend.Delete()
                    Catch
                    End Try
                        .HasTitle = False
                        .HasTitle = True
                        .ChartTitle.text = "Symmetry plot - " & strTitle
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.text = "Lower distance to median"
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                        .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.text = "Upper distance to median"
                End With
                ExcelChartAxes.PlaceBottom(chartShape.Chart)
                ChartAccessibility.Apply(ChartSemanticDescription.Create("Symmetry plot - " & If(strTitle, String.Empty),
                    "Upper distance to median", "Lower distance to median",
                    "Paired ordered distances from the sample median. The identity reference y = x compares upper and lower spread descriptively; it is not a confidence interval or a hypothesis decision threshold."),
                    Sub(value) chartShape.AlternativeText = value)
            End With
            Catch failure As Exception
                Try
                    chartShape.Delete()
                Catch cleanup As Exception
                    failure.Data("OwnedChartCleanupFailure") = cleanup
                End Try
                Throw
            End Try
        End Sub
    End Class
End Namespace
