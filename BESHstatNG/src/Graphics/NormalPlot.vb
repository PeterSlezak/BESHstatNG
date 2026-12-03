Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports Microsoft.Office.Interop.Excel

Namespace graphics


    ''' <summary>
    ''' Implements a normal probability plot (Q–Q plot) for assessing normality of a
    ''' univariate dataset.  
    ''' 
    ''' The class supports:
    ''' <list type="bullet">
    '''   <item><description>Computation of normal scores using Blom, Rankit, or Van der Waerden formulas</description></item>
    '''   <item><description>Reference‑line estimation using SPSS, OLS, or R‑style quartile matching</description></item>
    '''   <item><description>Excel scatter‑plot generation with optional reference line</description></item>
    ''' </list>
    ''' 
    ''' External dependencies:
    ''' <list type="bullet">
    '''   <item><description><c>ComputeAvgRanks</c> — rank computation with ties</description></item>
    '''   <item><description><c>NormSInv</c>, <c>QNorm</c> — inverse normal CDF</description></item>
    '''   <item><description><c>Slope</c>, <c>Intercept</c> — linear regression helpers</description></item>
    '''   <item><description><c>QuartilesComp</c> — quartile computation</description></item>
    '''   <item><description><c>GeneralScatterPlot</c> — Excel scatter‑plot generator</description></item>
    ''' </list>
    ''' </summary>
    Public Class NormalPlot
        ''' <summary>Sorted input data.</summary>
        Private pData() As Double

        ''' <summary>Name of the variable being analyzed.</summary>
        Private pvarName As String

        ''' <summary>Number of observations.</summary>
        Private n As Integer

        ''' <summary>Computed normal scores (Z‑values).</summary>
        Private pZ() As Double

        ''' <summary>Computed plotting positions (probabilities).</summary>
        Private pP() As Double

        ''' <summary>Reference line coordinates (2×2 matrix: Xmin/Xmax, Ymin/Ymax).</summary>
        Private pRefLine(1, 1) As Double

        ''' <summary>Normal score method used (Blom, Rankit, Van der Waerden).</summary>
        Private pstrNormalScores As String
        Private ReadOnly pObservationOrder As NormalPlotObservationOrder
        Private ReadOnly pPlotGroups As Global.BESHStatNG.Excel.Common.OrderedPlotGroups
        Private pstrLineMethod As String

        ''' <summary>
        ''' Initializes the normal plot object by sorting the data and storing the
        ''' variable name.
        ''' </summary>
        ''' <param name="arrData">Numeric data to be analyzed.</param>
        ''' <param name="varName">Name of the variable.</param>
        Sub New(arrData() As Double, varName As String)
            'Preserve sorted-input immutability.
            pObservationOrder = New NormalPlotObservationOrder(arrData)
            pData = pObservationOrder.Data
            Dim labels As New Global.BESHStatNG.Excel.Common.OrderedPlotGroups(
                New Global.BESHStatNG.Excel.Common.GroupedNumericData({varName}, {arrData}))
            Me.pvarName = labels.DisplayLabels(0)
            pPlotGroups = labels
            n = pData.Length
        End Sub

        ''' <summary>
        ''' Computes normal scores (expected Z‑values) using one of three methods:
        ''' <list type="bullet">
        '''   <item><description><c>Blom</c>: (r − 0.375) / (n + 0.25)</description></item>
        '''   <item><description><c>Rankit</c>: (r − 0.5) / n</description></item>
        '''   <item><description><c>Van der Waerden</c>: r / (n + 1)</description></item>
        ''' </list>
        ''' where <c>r</c> is the average rank of each observation.
        ''' 
        ''' The resulting probabilities are transformed to Z‑scores using
        ''' <c>NormSInv</c>.
        ''' </summary>
        ''' <param name="strMethod">Normal score method: Blom, Rankit, or Van Der Waerden.</param>
        ''' <returns>An array of Z‑scores for the normal probability plot.</returns>
        Public Function compute(strMethod As String) As Double()
            pstrNormalScores = strMethod
            Dim result = NormalPlotDataCore.Scores(pData, strMethod)
            Dim series = NormalPlotSeriesData.Project(pObservationOrder, result.Probabilities, result.NormalScores, strMethod, pRefLine, pstrLineMethod)
            pZ = series.Y
            pP = series.Probabilities
            Return pZ
        End Function

        ''' <summary>
        ''' Computes the reference line for the normal probability plot using one of
        ''' three methods:
        ''' 
        ''' <list type="bullet">
        '''   <item><description><c>SPSS</c> — matches min/max Z‑scores to corresponding
        '''     theoretical quantiles using sample mean and SD.</description></item>
        '''   <item><description><c>OLS</c> — ordinary least squares regression of
        '''     <c>pData</c> on <c>pZ</c>.</description></item>
        '''   <item><description><c>R</c> — uses first and third quartiles of data and
        '''     corresponding theoretical Z‑scores.</description></item>
        ''' </list>
        ''' 
        ''' The method returns a 2×2 matrix:
        ''' <code>
        ''' [ (Xmin, Ymin),
        '''   (Xmax, Ymax) ]
        ''' </code>
        ''' defining the endpoints of the reference line.
        ''' </summary>
        ''' <param name="strMethod">Reference‑line method: SPSS, OLS, or R.</param>
        ''' <returns>A 2×2 matrix containing X and Y coordinates of the line endpoints.</returns>
        Public Function computeRefLIne(strMethod As String) As Double(,)
            If IsConstant Then
                'There is no fitted reference line for zero spread. Keep the existing
                'coordinate shape with explicitly unavailable Y, for per-group planning.
                pstrLineMethod = strMethod
                pRefLine = {{pData(0), Double.NaN}, {pData(0), Double.NaN}}
                Return pRefLine
            End If
            pRefLine = NormalPlotDataCore.ReferenceLine(pData, pP, pZ, pstrNormalScores, strMethod)
            pstrLineMethod = strMethod
            pRefLine = PlotSeries().ReferenceLine
            Return pRefLine
        End Function

        Friend ReadOnly Property IsConstant As Boolean
            Get
                Return n > 0 AndAlso Not Double.IsNaN(pData(0)) AndAlso Not Double.IsInfinity(pData(0)) AndAlso pData(0) = pData(n - 1)
            End Get
        End Property
        Friend Const ConstantGeometryDiagnostic As String = "Normal plot unavailable: constant observations have no positive spread."

        ''' <summary>Copy-safe current coordinates, including caller edits to legacy
        ''' returned score/line arrays. Does not trigger scoring or fitting.</summary>
        Public Function PlotSeries() As NormalPlotSeriesData
            Return NormalPlotSeriesData.Project(pObservationOrder, pP, pZ, pstrNormalScores, pRefLine, pstrLineMethod)
        End Function

        ''' <summary>Input and sorted/chart ordinals only: this constructor receives
        ''' no physical source rows. Common can project supplied rows separately.</summary>
        Public Function PlotPointOrder() As System.Collections.Generic.IReadOnlyList(Of Global.BESHStatNG.Excel.Common.OrderedPlotPoint)
            Return pPlotGroups.PointOrder(0, pObservationOrder.SortedToSource)
        End Function

        Private detrendedSpecBuilds As Integer

        ''' <summary>Per-invocation test seam: how many times <see cref="DetrendedSpec"/> was
        ''' built on this instance (the one-spec contract expects exactly one per selected
        ''' variable, zero when unselected).</summary>
        Friend ReadOnly Property DetrendedSpecBuildCount As Integer
            Get
                Return detrendedSpecBuilds
            End Get
        End Property

        ''' <summary>Builds the reviewed portable detrended spec from the current
        ''' completed snapshot (after compute/computeRefLIne). No second scoring, ranking or
        ''' line fit is performed; the legacy computation is untouched. Counted once per call
        ''' so callers can prove the spec is built exactly once per variable.</summary>
        Public Function DetrendedSpec() As Global.BESHStatNG.Excel.Common.DetrendedNormalPlotSpec
            detrendedSpecBuilds += 1
            Return Global.BESHStatNG.Excel.Common.DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(PlotSeries()))
        End Function

        ''' <summary>Pure detrended chart plan for the variable, derived from
        ''' <see cref="DetrendedSpec"/> with no recomputation of residuals.</summary>
        Public Function DetrendedPlan() As DetrendedNormalPlotPlan
            Return DetrendedNormalPlotPlan.Build(DetrendedSpec(), pvarName)
        End Function

        ''' <summary>
        ''' Creates a normal probability plot (Q–Q plot) in an Excel worksheet.
        ''' 
        ''' Features:
        ''' <list type="bullet">
        '''   <item><description>Scatter plot of observed data vs. expected Z‑scores</description></item>
        '''   <item><description>Automatic chart title and axis labeling</description></item>
        '''   <item><description>Reference line overlay using <c>pRefLine</c></description></item>
        '''   <item><description>Integration with <c>GeneralScatterPlot</c></description></item>
        ''' </list>
        ''' </summary>
        ''' <param name="ws">Worksheet where the plot will be created.</param>
        Public Sub addChart(ws As Worksheet)
            If IsConstant Then Throw New InvalidOperationException(ConstantGeometryDiagnostic)
            Dim series=PlotSeries(),allocated As Shape=Nothing,owned As ChartObject=Nothing
            Try
                Dim chart=GeneralScatterPlotOwned(series.X,series.Y,"Normal Expected Scores","Observed: " & pvarName,ws,allocated)
                owned=DirectCast(chart.Parent,ChartObject)
                ApplyOrdinaryChartTitles(chart,OrdinaryChartTitle())
                chart.SeriesCollection.NewSeries()
                With chart.SeriesCollection(2)
                    .XValues=series.ReferenceX : .Values=series.ReferenceY
                    .Name="Descriptive reference: " & series.LineMethod
                    .MarkerStyle=XlMarkerStyle.xlMarkerStyleNone
                    .Border.Color=RGB(255,0,0)
                    With .Format.Line
                        .Visible=True : .ForeColor.RGB=RGB(255,0,0) : .Weight=1.5
                    End With
                End With
                ChartAccessibility.Apply(OrdinaryChartDescription(series),Sub(value) allocated.AlternativeText=value)
            Catch failure As Exception
                If allocated IsNot Nothing Then
                    DeleteFailedChart(failure, Sub() allocated.Delete())
                ElseIf owned IsNot Nothing Then
                    DeleteFailedChart(failure, Sub() owned.Delete())
                End If
                Throw
            End Try
        End Sub

        Friend Function OrdinaryChartTitle() As String
            Return "Normal Q-Q Plot" & vbLf & pvarName & " - " & pstrNormalScores & " scores / " & pstrLineMethod & " reference (descriptive)"
        End Function

        Friend Function OrdinaryChartDescription(series As NormalPlotSeriesData) As String
            Return Global.BESHStatNG.Excel.Common.ChartSemanticDescription.Create(OrdinaryChartTitle(),"Observed: " & pvarName,"Normal expected scores",
                series.ScoreMethod & " normal scores; " & series.LineMethod & " descriptive reference line. Points and reference reuse the stored preparation; no confidence band or normality-test decision is plotted.")
        End Function

        ''' <summary>Combined-mode overload only: identical ordinary chart style to
        ''' <see cref="addChart"/>, but anchored explicitly and returning the owned
        ''' <see cref="ChartObject"/> so the caller can position the same object after the
        ''' report extent. The default <see cref="addChart"/> path is unchanged.</summary>
        Public Function addChartAt(ws As Worksheet, left As Double, top As Double) As ChartObject
            If IsConstant Then Throw New InvalidOperationException(ConstantGeometryDiagnostic)
            Dim series = PlotSeries()

            ' Capture the owned identity at the allocation boundary; any later failure
            ' (Chart/Parent conversion, titles, reference line, anchoring) deletes only
            ' this newly created chart, never unrelated objects.
            Dim owned As ChartObject = Nothing
            Dim allocated As Shape = Nothing
            Try
                Dim ch = GeneralScatterPlotOwned(series.X, series.Y, "Normal Expected Scores", "Observed: " & Me.pvarName, ws, allocated)
                owned = DirectCast(ch.Parent, ChartObject)
                ApplyOrdinaryChartTitles(ch,OrdinaryChartTitle())
                With ch
                    .SeriesCollection.NewSeries
                    With .SeriesCollection(2)
                        .XValues = series.ReferenceX
                        .Values = series.ReferenceY
                        .Name = "Descriptive reference: " & series.LineMethod
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                        .Border.Color = RGB(255, 0, 0)
                        With .Format.Line
                            .Visible = True
                            .ForeColor.RGB = RGB(255, 0, 0)
                            .Weight = 1.5
                        End With
                    End With
                End With
                ChartAccessibility.Apply(OrdinaryChartDescription(series),Sub(value) allocated.AlternativeText=value)
                owned.Left = left
                owned.Top = top
                Return owned
            Catch failure As Exception
                If owned IsNot Nothing Then
                    DeleteFailedChart(failure, Sub() owned.Delete())
                ElseIf allocated IsNot Nothing Then
                    'No ChartObject identity was obtained; retire the allocated shape itself.
                    DeleteFailedChart(failure, Sub() allocated.Delete())
                End If
                Throw
            End Try
        End Function

        Private Shared Sub DeleteFailedChart(failure As Exception, discard As System.Action)
            Try
                discard()
            Catch cleanup As Exception
                failure.Data("OwnedChartCleanupFailure") = cleanup
                If Not TypeOf failure Is OperationCanceledException AndAlso Not TypeOf failure Is DocumentLifecycleException Then
                    Throw New AggregateException("Normal Q-Q chart creation failed and owned cleanup is incomplete.", failure, cleanup)
                End If
            End Try
        End Sub

        Private Shared Sub ApplyOrdinaryChartTitles(ch As Chart,title As String)
            ch.HasLegend=False
            ch.HasTitle=True
            ch.ChartTitle.Text=title
        End Sub

        ''' <summary>Creates the detrended normal Q-Q chart (marker-only delta series
        ''' plus horizontal zero reference) from a freshly built plan at an explicit anchor and
        ''' returns the owned <see cref="ChartObject"/>. Throws the plan diagnostic instead of
        ''' creating a false plot when the detrended feature is unavailable.</summary>
        Public Function addDetrendedChart(ws As Worksheet, left As Double, top As Double) As ChartObject
            Return addDetrendedChart(ws, left, top, DetrendedPlan())
        End Function

        ''' <summary>One-spec overload: renders the exact prepared plan (built once from
        ''' the completed legacy snapshot) without rebuilding the spec/plan.</summary>
        Public Function addDetrendedChart(ws As Worksheet, left As Double, top As Double, plan As DetrendedNormalPlotPlan) As ChartObject
            Return DirectCast(RenderDetrendedChart(New ExcelDetrendedChartSurface(ws), plan, left, top), ChartObject)
        End Function

    End Class
End Namespace
