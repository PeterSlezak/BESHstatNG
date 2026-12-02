Option Explicit On
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
' Host net48 project convention (NormalPlot.vb / ChartingFunc.vb): Option Explicit On only,
' because the Office PIA exposes late-bound members; portable Core/Common stay Option Strict On.

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Microsoft.Office.Interop.Excel

Namespace graphics

    ''' <summary>Normal Plot output route derived from the three output flags.</summary>
    Public Enum NormalPlotRoute
        ''' <summary>No output at all: rejected before any destination creation.</summary>
        Invalid = 0
        ''' <summary>Descriptive table only: no Q-Q scoring and no charts.</summary>
        DescriptiveOnly = 1
        ''' <summary>Ordinary chart only (possibly with descriptive): legacy default path.</summary>
        OrdinaryOnly = 2
        ''' <summary>Detrended-enabled combined route (with/without ordinary and/or descriptive).</summary>
        Combined = 3
    End Enum

    ''' <summary>Normal Plot output selection: ordinary chart, detrended chart
    ''' and/or the existing descriptive table. Pure validation/route used before any
    ''' destination creation; descriptive-only is valid when selected, no output at all
    ''' is rejected.</summary>
    Public NotInheritable Class NormalPlotChartSelection
        Public Sub New(ordinary As Boolean, detrended As Boolean, descriptive As Boolean)
            Me.Ordinary = ordinary : Me.Detrended = detrended : Me.Descriptive = descriptive
            If Not AnyOutput Then
                Route = NormalPlotRoute.Invalid
            ElseIf Not AnyChart Then
                Route = NormalPlotRoute.DescriptiveOnly
            ElseIf Not Detrended Then
                Route = NormalPlotRoute.OrdinaryOnly
            Else
                Route = NormalPlotRoute.Combined
            End If
        End Sub

        Public ReadOnly Property Ordinary As Boolean
        Public ReadOnly Property Detrended As Boolean
        Public ReadOnly Property Descriptive As Boolean
        Public ReadOnly Property Route As NormalPlotRoute

        Public ReadOnly Property AnyChart As Boolean
            Get
                Return Ordinary OrElse Detrended
            End Get
        End Property

        Public ReadOnly Property AnyOutput As Boolean
            Get
                Return AnyChart OrElse Descriptive
            End Get
        End Property

        ''' <summary>Returns "" when the selection is valid, otherwise an explicit
        ''' user-facing validation message (shown before any destination creation).</summary>
        Public Function Validate() As String
            If Not AnyOutput Then Return "Select at least one output: Normal Q-Q Plot, Detrended Normal Q-Q Plot or Full Descriptive Statistics."
            Return ""
        End Function
    End Class

    ''' <summary>Pure, renderer-neutral detrended chart plan built from the reviewed
    ''' 68 spec (no second score/line/residual computation). Carries the marker-only data
    ''' series (observed X, signed delta), the two-point horizontal zero reference, titles,
    ''' and finite axis scales whose Y bounds always include zero and all deltas (valid for
    ''' positive-only, negative-only and all-zero residual series). Axis scales reuse the
    ''' legacy <see cref="Global.BESHStatNG.Core.ChartAxisScalingCore"/> result only when it is
    ''' finite, ordered, positive-major-unit and enclosing all points and the zero-line
    ''' endpoints; otherwise a narrow deterministic local enclosure correction is applied,
    ''' and if no safe finite enclosing scale exists the plan is unavailable with a plot-only
    ''' diagnostic. The shared legacy scaler itself is unchanged. All getters copy.</summary>
    Public NotInheritable Class DetrendedNormalPlotPlan
        Private ReadOnly seriesXData() As Double, seriesYData() As Double, zeroXData() As Double, zeroYData() As Double
        Private ReadOnly xScaleData As Global.BESHStatNG.Core.ChartAxisScaleResult, yScaleData As Global.BESHStatNG.Core.ChartAxisScaleResult

        Private Sub New(seriesXData() As Double, seriesYData() As Double, zeroXData() As Double, zeroYData() As Double,
                        chartTitle As String, chartSubtitle As String, xAxisTitle As String, yAxisTitle As String,
                        xScaleData As Global.BESHStatNG.Core.ChartAxisScaleResult, yScaleData As Global.BESHStatNG.Core.ChartAxisScaleResult,
                        diagnostic As String, available As Boolean)
            Me.seriesXData = Copy(seriesXData) : Me.seriesYData = Copy(seriesYData) : Me.zeroXData = Copy(zeroXData) : Me.zeroYData = Copy(zeroYData)
            Me.ChartTitle = If(chartTitle, "") : Me.ChartSubtitle = If(chartSubtitle, "")
            Me.XAxisTitle = If(xAxisTitle, "") : Me.YAxisTitle = If(yAxisTitle, "")
            Me.xScaleData = xScaleData : Me.yScaleData = yScaleData
            Me.Diagnostic = If(diagnostic, "") : Me.Available = available
        End Sub

        Private Shared Function Copy(values() As Double) As Double()
            Return If(values Is Nothing, Nothing, DirectCast(values.Clone(), Double()))
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        ''' <summary>True when the scale is finite, ordered, has a positive finite major unit
        ''' and encloses the whole [lo, hi] extent (all points and zero-line endpoints).</summary>
        Friend Shared Function ScaleEncloses(scale As Global.BESHStatNG.Core.ChartAxisScaleResult, lo As Double, hi As Double) As Boolean
            Return scale IsNot Nothing AndAlso Finite(scale.Min) AndAlso Finite(scale.Max) AndAlso Finite(scale.Scale) AndAlso
                   scale.Min <= lo AndAlso scale.Max >= hi AndAlso scale.Max > scale.Min AndAlso scale.Scale > 0
        End Function

        ''' <summary>Legacy scale when valid/enclosing; otherwise a narrow deterministic local
        ''' correction that expands outward to include the exact extremal coordinates (keeping a
        ''' valid legacy major unit when present, else a finite fallback major unit). Returns
        ''' Nothing when no safe finite enclosing scale exists.</summary>
        Friend Shared Function BuildScale(lo As Double, hi As Double) As Global.BESHStatNG.Core.ChartAxisScaleResult
            If Not Finite(lo) OrElse Not Finite(hi) OrElse lo > hi Then Return Nothing
            Dim legacy = Global.BESHStatNG.Core.ChartAxisScalingCore.Compute(lo, hi)
            If ScaleEncloses(legacy, lo, hi) Then Return legacy
            Dim nMin As Double, nMax As Double, major As Double
            If legacy IsNot Nothing AndAlso Finite(legacy.Min) AndAlso Finite(legacy.Max) AndAlso Finite(legacy.Scale) AndAlso legacy.Scale > 0 Then
                nMin = Math.Min(legacy.Min, lo)
                nMax = Math.Max(legacy.Max, hi)
                major = legacy.Scale
            Else
                nMin = lo
                nMax = hi
                Dim span = hi - lo
                If Finite(span) AndAlso span > 0 Then
                    major = span / 5.0R
                Else
                    major = 1.0R
                End If
                If Not Finite(major) OrElse major <= 0 Then major = 1.0R
            End If
            If Not Finite(nMin) OrElse Not Finite(nMax) OrElse nMax <= nMin Then Return Nothing
            Dim corrected = New Global.BESHStatNG.Core.ChartAxisScaleResult(nMin, nMax, major)
            If Not ScaleEncloses(corrected, lo, hi) Then Return Nothing
            Return corrected
        End Function

        Public Shared Function Build(spec As Global.BESHStatNG.Excel.Common.DetrendedNormalPlotSpec, varName As String) As DetrendedNormalPlotPlan
            If spec Is Nothing Then Return New DetrendedNormalPlotPlan(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), "", "", "", "", Nothing, Nothing, "Detrended normal Q-Q: missing 68 spec.", False)
            If Not spec.Available Then Return New DetrendedNormalPlotPlan(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), spec.ChartTitle, "", spec.XAxisTitle, spec.YAxisTitle, Nothing, Nothing, spec.Diagnostic, False)
            Dim x = spec.X, delta = spec.Delta
            Dim name = If(varName, "")
            Dim xLo = x(0), xHi = x(x.Length - 1)
            Dim yLo = Math.Min(0.0R, delta.Min()), yHi = Math.Max(0.0R, delta.Max())
            Dim xScale = BuildScale(xLo, xHi)
            Dim yScale = BuildScale(yLo, yHi)
            If xScale Is Nothing OrElse yScale Is Nothing Then Return New DetrendedNormalPlotPlan(Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), Array.Empty(Of Double)(), spec.ChartTitle, "", spec.XAxisTitle, spec.YAxisTitle, Nothing, Nothing, "Detrended Normal Q-Q Plot: axis bounds are not safely representable for this dataset; no chart is created.", False)
            Dim subtitle = name & " — " & spec.ScoreMethod & " scores / " & spec.LineMethod & " reference line"
            Return New DetrendedNormalPlotPlan(x, delta, spec.ZeroLineX, spec.ZeroLineY, spec.ChartTitle, subtitle,
                                                 "Observed: " & name, "Deviation from normal (signed delta, normal-score units)",
                                                 xScale, yScale, "", True)
        End Function

        Public ReadOnly Property Available As Boolean
        Public ReadOnly Property Diagnostic As String
        Public ReadOnly Property ChartTitle As String
        Public ReadOnly Property ChartSubtitle As String
        Public ReadOnly Property XAxisTitle As String
        Public ReadOnly Property YAxisTitle As String
        Public ReadOnly Property SeriesName As String = "Deviation from normal"
        Public ReadOnly Property ZeroLineName As String = "Zero reference"
        Public ReadOnly Property Width As Double = 480.0R
        Public ReadOnly Property Height As Double = 300.0R

        Public ReadOnly Property SeriesX As Double()
            Get
                Return Copy(seriesXData)
            End Get
        End Property

        Public ReadOnly Property SeriesY As Double()
            Get
                Return Copy(seriesYData)
            End Get
        End Property

        Public ReadOnly Property ZeroLineX As Double()
            Get
                Return Copy(zeroXData)
            End Get
        End Property

        Public ReadOnly Property ZeroLineY As Double()
            Get
                Return Copy(zeroYData)
            End Get
        End Property

        Public ReadOnly Property XScale As Global.BESHStatNG.Core.ChartAxisScaleResult
            Get
                Return xScaleData
            End Get
        End Property

        Public ReadOnly Property YScale As Global.BESHStatNG.Core.ChartAxisScaleResult
            Get
                Return yScaleData
            End Get
        End Property
    End Class

    ''' <summary>Narrow chart surface. PIA-free so managed tests can record it;
    ''' production implements it over a real Worksheet. Render returns the owned chart
    ''' identity (ChartObject in production).</summary>
    Public Interface IDetrendedChartSurface
        Function Render(plan As DetrendedNormalPlotPlan, left As Double, top As Double, width As Double, height As Double) As Object
    End Interface

    ''' <summary>Production route helpers.</summary>
    Public Module DetrendedNormalPlotChart
        ''' <summary>Production route: guards availability (an unavailable spec never
        ''' yields a false empty/zero plot) and delegates rendering to the surface with the
        ''' exact prepared plan (no recomputation).</summary>
        Public Function RenderDetrendedChart(surface As IDetrendedChartSurface, plan As DetrendedNormalPlotPlan, left As Double, top As Double) As Object
            If surface Is Nothing Then Throw New ArgumentNullException(NameOf(surface))
            If plan Is Nothing Then Throw New ArgumentNullException(NameOf(plan))
            If Not plan.Available Then Throw New InvalidOperationException(plan.Diagnostic)
            Return surface.Render(plan, left, top, plan.Width, plan.Height)
        End Function

        ''' <summary>Builds one detrended spec/plan per selected variable, exactly once per
        ''' completed legacy NormalPlot instance (C2 one-spec contract; includes unavailable
        ''' cases). Unselected variables get a Nothing plan and are never built.</summary>
        Public Function BuildPlansOnce(normList As IReadOnlyList(Of NormalPlot), names As String(), detrendedSelected As Boolean) As DetrendedNormalPlotPlan()
            If normList Is Nothing Then Throw New ArgumentNullException(NameOf(normList))
            Dim plans(normList.Count - 1) As DetrendedNormalPlotPlan
            For i As Integer = 0 To normList.Count - 1
                If detrendedSelected Then
                    Dim name = If(names Is Nothing OrElse i >= names.Length, "", names(i))
                    plans(i) = DetrendedNormalPlotPlan.Build(normList(i).DetrendedSpec(), name)
                End If
            Next
            Return plans
        End Function
    End Module

    ''' <summary>Testable output transaction for the Normal Plot routes that need
    ''' bounded ownership/placement/fault behavior (descriptive-only and the combined
    ''' detrended-enabled route). The ordinary-only default route stays in the legacy path.
    ''' Shipping callbacks are supplied by RunNormalPlot; managed tests record them.</summary>
    Public NotInheritable Class NormalPlotChartRun

        ''' <summary>Shipping/recorded callbacks. Create* must return the owned chart identity
        ''' as early as possible and clean their own incomplete creation on failure; the run
        ''' only ever deletes identities it created in this invocation.</summary>
        Public NotInheritable Class Callbacks
            ''' <summary>variable index, left, top -> owned chart identity.</summary>
            Public CreateOrdinary As Func(Of Integer, Double, Double, Object)
            ''' <summary>variable index, left, top -> owned chart identity.</summary>
            Public CreateDetrended As Func(Of Integer, Double, Double, Object)
            Public WriteDescriptive As System.Action
            ''' <summary>Overwrite consent; False = decline (nothing created/written).</summary>
            Public AskConsent As Func(Of Boolean)
            ''' <summary>afterWrite -> {left, top} of the destination anchor.</summary>
            Public ReadAnchor As Func(Of Boolean, Double())
            ''' <summary>owned -> {width, height} captured at creation.</summary>
            Public GetSize As Func(Of Object, Double())
            ''' <summary>owned, left, top, width, height: restore dimensions then move.</summary>
            Public MoveChart As System.Action(Of Object, Double, Double, Double, Double)
            Public DeleteChart As System.Action(Of Object)

            Public Sub New(createOrdinary As Func(Of Integer, Double, Double, Object),
                           createDetrended As Func(Of Integer, Double, Double, Object),
                           writeDescriptive As System.Action,
                           askConsent As Func(Of Boolean),
                           readAnchor As Func(Of Boolean, Double()),
                           getSize As Func(Of Object, Double()),
                           moveChart As System.Action(Of Object, Double, Double, Double, Double),
                           deleteChart As System.Action(Of Object))
                If createOrdinary Is Nothing OrElse createDetrended Is Nothing OrElse writeDescriptive Is Nothing OrElse
                   askConsent Is Nothing OrElse readAnchor Is Nothing OrElse getSize Is Nothing OrElse
                   moveChart Is Nothing OrElse deleteChart Is Nothing Then Throw New ArgumentNullException(NameOf(createOrdinary), "All run callbacks are required.")
                Me.CreateOrdinary = createOrdinary : Me.CreateDetrended = createDetrended : Me.WriteDescriptive = writeDescriptive
                Me.AskConsent = askConsent : Me.ReadAnchor = readAnchor : Me.GetSize = getSize : Me.MoveChart = moveChart : Me.DeleteChart = deleteChart
            End Sub
        End Class

        ''' <summary>One created chart: variable, kind, owned identity, dimensions at creation.</summary>
        Public NotInheritable Class Entry
            Friend Sub New(variableIndex As Integer, isDetrended As Boolean, owned As Object, width As Double, height As Double)
                Me.VariableIndex = variableIndex : Me.IsDetrended = isDetrended : Me.Owned = owned : Me.Width = width : Me.Height = height
            End Sub
            Public ReadOnly Property VariableIndex As Integer
            Public ReadOnly Property IsDetrended As Boolean
            Public ReadOnly Property Owned As Object
            Public ReadOnly Property Width As Double
            Public ReadOnly Property Height As Double
        End Class

        Public NotInheritable Class DetrendedChartResult
            Friend Sub New(declined As Boolean, created As List(Of Entry), placed As List(Of Entry), notices As List(Of String))
                Me.Declined = declined : Me.Created = New List(Of Entry)(created).AsReadOnly() : Me.Placed = New List(Of Entry)(placed).AsReadOnly() : Me.Notices = New List(Of String)(notices).AsReadOnly()
            End Sub
            ''' <summary>True when consent was declined (or selection invalid): nothing was created or written.</summary>
            Public ReadOnly Property Declined As Boolean
            Public ReadOnly Property Created As IReadOnlyList(Of Entry)
            Public ReadOnly Property Placed As IReadOnlyList(Of Entry)
            Public ReadOnly Property Notices As IReadOnlyList(Of String)
        End Class

        ''' <summary>Executes the output transaction: consent preflight → create requested owned
        ''' charts at the destination BEFORE any report write → write unchanged descriptive
        ''' output → move the same chart objects to the actual post-write anchor with 24 pt
        ''' stacking, ordinary then detrended per variable. The owned identity is registered
        ''' immediately on successful creation and the size readback is validated (two finite
        ''' positive coordinates); any failure before transfer to the run list releases that
        ''' identity exactly once. Write failure deletes only the provisional charts of this
        ''' invocation and rethrows; creation/movement failure deletes only the incomplete owned
        ''' chart and records a notice. The final anchor is read only when provisional charts
        ''' exist and is validated; if it cannot be read, every provisional chart is removed and
        ''' a placement-only notice is reported while written tables are kept. Declined consent
        ''' creates and writes nothing.</summary>
        Public Shared Function Execute(selection As NormalPlotChartSelection, names As String(), plans As DetrendedNormalPlotPlan(), cb As Callbacks) As DetrendedChartResult
            If selection Is Nothing Then Throw New ArgumentNullException(NameOf(selection))
            If cb Is Nothing Then Throw New ArgumentNullException(NameOf(cb))
            Dim notices As New List(Of String)
            If selection.Route = NormalPlotRoute.Invalid Then Return New DetrendedChartResult(True, New List(Of Entry)(), New List(Of Entry)(), New List(Of String)() From {selection.Validate()})
            Dim count As Integer = If(names Is Nothing, 0, names.Length)
            If plans IsNot Nothing AndAlso plans.Length <> count Then Throw New ArgumentException("plans must match the variable count.", NameOf(plans))

            If selection.Descriptive AndAlso Not cb.AskConsent() Then Return New DetrendedChartResult(True, New List(Of Entry)(), New List(Of Entry)(), New List(Of String)())

            Dim created As New List(Of Entry)
            Dim baseAnchor As Double() = If(selection.Ordinary OrElse selection.Detrended, cb.ReadAnchor(False), Nothing)
            For i As Integer = 0 To count - 1
                Dim left As Double, top As Double
                If baseAnchor IsNot Nothing Then
                    left = baseAnchor(0) : top = baseAnchor(1) + i * 24.0R
                End If
                If selection.Ordinary Then
                    Dim co As Object = Nothing
                    Try
                        co = cb.CreateOrdinary(i, left, top)
                        If co Is Nothing Then Throw New InvalidOperationException("Chart ownership is missing.")
                        Dim w As Double, h As Double
                        ReadSize(cb.GetSize(co), w, h)
                        created.Add(New Entry(i, False, co, w, h))
                    Catch ex As Exception
                        ' the run owns the identity from successful creation: release it exactly
                        ' once before recording the failure (never delete by count/name/scan)
                        ReleaseOwned(cb, co, notices, names(i) & " (Normal Q-Q Plot)")
                        notices.Add(names(i) & " (Normal Q-Q Plot): " & ex.Message)
                    End Try
                End If
                If selection.Detrended Then
                    If plans IsNot Nothing AndAlso plans(i) IsNot Nothing AndAlso plans(i).Available Then
                        Dim co As Object = Nothing
                        Try
                            co = cb.CreateDetrended(i, left, top)
                            If co Is Nothing Then Throw New InvalidOperationException("Chart ownership is missing.")
                            Dim w As Double, h As Double
                            ReadSize(cb.GetSize(co), w, h)
                            created.Add(New Entry(i, True, co, w, h))
                        Catch ex As Exception
                            ReleaseOwned(cb, co, notices, names(i) & " (Detrended Normal Q-Q Plot)")
                            notices.Add(names(i) & " (Detrended Normal Q-Q Plot): " & ex.Message)
                        End Try
                    Else
                        Dim diag = If(plans IsNot Nothing AndAlso plans(i) IsNot Nothing, plans(i).Diagnostic, "no detrended plan")
                        notices.Add(names(i) & " (Detrended Normal Q-Q Plot): " & diag)
                    End If
                End If
            Next

            If selection.Descriptive Then
                Try
                    cb.WriteDescriptive()
                Catch
                    For Each e In created
                        ReleaseOwned(cb, e.Owned, notices, names(e.VariableIndex) & If(e.IsDetrended, " (Detrended Normal Q-Q Plot)", " (Normal Q-Q Plot)"))
                    Next
                    Throw
                End Try
            End If

            Dim placed As New List(Of Entry)
            If created.Count > 0 Then
                ' The final anchor is only needed when provisional charts exist. Read it
                ' defensively: a throwing/missing/malformed/nonfinite anchor is a
                ' placement-only failure that removes this invocation's provisional charts
                ' (cleanup continues past individual delete failures) and keeps any already
                ' written tables; no chart is ever claimed placed.
                Dim anchor2 As Double() = Nothing
                Dim anchorOk As Boolean = False
                Try
                    anchor2 = cb.ReadAnchor(True)
                    anchorOk = anchor2 IsNot Nothing AndAlso anchor2.Length >= 2 AndAlso Finite(anchor2(0)) AndAlso Finite(anchor2(1))
                Catch
                    anchorOk = False
                End Try
                If Not anchorOk Then
                    For Each e In created
                        ReleaseOwned(cb, e.Owned, notices, names(e.VariableIndex) & If(e.IsDetrended, " (Detrended Normal Q-Q Plot)", " (Normal Q-Q Plot)"))
                    Next
                    notices.Add("Chart placement unavailable: the final destination anchor could not be read; all provisional charts were removed and any written output was kept.")
                    Return New DetrendedChartResult(False, created, placed, notices)
                End If
                Dim left2 As Double = anchor2(0), topCursor As Double = anchor2(1)
                For Each e In created
                    Try
                        cb.MoveChart(e.Owned, left2, topCursor, e.Width, e.Height)
                        placed.Add(e)
                        topCursor += e.Height + 24.0R
                    Catch ex As Exception
                        ReleaseOwned(cb, e.Owned, notices, names(e.VariableIndex) & If(e.IsDetrended, " (Detrended Normal Q-Q Plot)", " (Normal Q-Q Plot)"))
                        notices.Add(names(e.VariableIndex) & If(e.IsDetrended, " (Detrended Normal Q-Q Plot)", " (Normal Q-Q Plot)") & " placement: " & ex.Message)
                    End Try
                Next
            End If
            Return New DetrendedChartResult(False, created, placed, notices)
        End Function

        Private Shared Function Finite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        ''' <summary>Validates the creation-time size readback: expected shape (two
        ''' coordinates) with finite, strictly positive width and height.</summary>
        Private Shared Sub ReadSize(sz As Double(), ByRef w As Double, ByRef h As Double)
            If sz Is Nothing OrElse sz.Length < 2 Then Throw New InvalidOperationException("Chart size readback is missing or malformed.")
            w = sz(0) : h = sz(1)
            If Not Finite(w) OrElse Not Finite(h) OrElse w <= 0 OrElse h <= 0 Then Throw New InvalidOperationException("Chart size readback is not finite and positive.")
        End Sub

        ''' <summary>Releases an owned identity exactly once; a failing delete never masks
        ''' the primary error and is itself reported as a cleanup notice.</summary>
        Private Shared Sub ReleaseOwned(cb As Callbacks, owned As Object, notices As List(Of String), context As String)
            If owned Is Nothing Then Return
            Try
                cb.DeleteChart(owned)
            Catch dex As Exception
                notices.Add(context & " cleanup: " & dex.Message)
            End Try
        End Sub
    End Class

    ''' <summary>Native renderer for the detrended normal Q-Q chart: one marker-only
    ''' XY scatter series (no connecting line) plus one two-point horizontal zero reference
    ''' series (line, no markers), finite enclosing axis bounds including zero, explicit
    ''' anchor, and the owned ChartObject returned for later positioning. Incomplete creations
    ''' are deleted before the exception propagates; unrelated charts/cells are never touched.</summary>
    Public NotInheritable Class ExcelDetrendedChartSurface
        Implements IDetrendedChartSurface

        Private ReadOnly ws As Worksheet

        Public Sub New(ws As Worksheet)
            If ws Is Nothing Then Throw New ArgumentNullException(NameOf(ws))
            Me.ws = ws
        End Sub

        Public Function Render(plan As DetrendedNormalPlotPlan, left As Double, top As Double, width As Double, height As Double) As Object Implements IDetrendedChartSurface.Render
            If plan Is Nothing Then Throw New ArgumentNullException(NameOf(plan))
            If Not plan.Available Then Throw New InvalidOperationException(plan.Diagnostic)
            Dim shape As Shape = ws.Shapes.AddChart()
            Try
                shape.Left = CSng(left) : shape.Top = CSng(top) : shape.Width = CSng(width) : shape.Height = CSng(height)
                Dim ch As Chart = shape.Chart
                With ch
                    .ChartType = XlChartType.xlXYScatter
                    Do Until .SeriesCollection.Count = 0
                        .SeriesCollection(1).Delete()
                    Loop
                    .Legend.Delete()
                    .Axes(XlAxisType.xlValue).MajorGridlines.Delete
                    .Axes(XlAxisType.xlCategory).MinimumScale = plan.XScale.Min
                    .Axes(XlAxisType.xlCategory).MaximumScale = plan.XScale.Max
                    .Axes(XlAxisType.xlCategory).MajorUnit = plan.XScale.Scale
                    .Axes(XlAxisType.xlValue).MinimumScale = plan.YScale.Min
                    .Axes(XlAxisType.xlValue).MaximumScale = plan.YScale.Max
                    .Axes(XlAxisType.xlValue).MajorUnit = plan.YScale.Scale
                    .Axes(XlAxisType.xlValue).CrossesAt = -1.0E+100
                    .Axes(XlAxisType.xlCategory).CrossesAt = -1.0E+100

                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(1)
                        .XValues = plan.SeriesX
                        .Values = plan.SeriesY
                        .Name = plan.SeriesName
                        .MarkerStyle = 8
                        .MarkerSize = 5
                        .MarkerForegroundColor = RGB(100, 100, 100)
                        .Format.Fill.Visible = False
                    End With

                    .SeriesCollection.NewSeries()
                    With .SeriesCollection(2)
                        .XValues = plan.ZeroLineX
                        .Values = plan.ZeroLineY
                        .Name = plan.ZeroLineName
                        .MarkerStyle = XlMarkerStyle.xlMarkerStyleNone
                        .Border.Color = RGB(255, 0, 0)
                        With .Format.Line
                            .Visible = True
                            .ForeColor.RGB = RGB(255, 0, 0)
                            .Weight = 1.5
                        End With
                    End With

                    ApplyTitles(ch, plan)
                End With
                ChartAccessibility.Apply(Global.BESHStatNG.Excel.Common.ChartSemanticDescription.Create(plan.ChartTitle & " / " & plan.ChartSubtitle,
                    plan.XAxisTitle,plan.YAxisTitle,"Descriptive signed deviation: stored normal score minus the selected reference value at observed x. Zero reference means zero deviation; no confidence band or normality-test decision is plotted."),
                    Sub(value) shape.AlternativeText=value)
                Return ch.Parent
            Catch
                Try
                    shape.Delete()
                Catch
                End Try
                Throw
            End Try
        End Function

        ' Separate method because a Try block cannot contain On Error statements.
        Private Shared Sub ApplyTitles(ch As Chart, plan As DetrendedNormalPlotPlan)
            With ch
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlValue, XlAxisGroup.xlPrimary).AxisTitle.Text = plan.YAxisTitle
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = False
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).HasTitle = True
                .Axes(XlAxisType.xlCategory, XlAxisGroup.xlPrimary).AxisTitle.Text = plan.XAxisTitle
                .HasTitle = False
                .HasTitle = True
                .ChartTitle.Text = plan.ChartTitle & vbLf & plan.ChartSubtitle
            End With
        End Sub
    End Class
End Namespace
