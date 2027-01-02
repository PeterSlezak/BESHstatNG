Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Namespace Nca
    Public Enum NcaRoute
        EV = 0
        Bolus = 1
        Infusion = 2
    End Enum

    Public Enum NcaIntegration
        Linear = 0
        LogLinear = 1
        LinearUpLogDown = 2
    End Enum

    Public Enum NcaOrigin
        [Default] = 0
        Supplied = 1
        BackExtrapolated = 2
        FirstSample = 3
    End Enum

    ''' <summary>A dose-relative time in hours and concentration in mg/L. NaN concentration marks a known-time gap.</summary>
    Public NotInheritable Class NcaPoint
        Public Sub New(time As Double, concentration As Double, row As Integer, Optional observed As Boolean = True)
            Me.New(time, concentration, row, 0.0, observed)
        End Sub

        Public Sub New(time As Double, concentration As Double, row As Integer, timeUncertainty As Double,
                       Optional observed As Boolean = True)
            Me.Time = time
            Me.TimeUncertainty = timeUncertainty
            Me.Concentration = concentration
            Me.Row = row
            Me.Observed = observed AndAlso row > 0
        End Sub

        Public ReadOnly Property Time As Double
        Public ReadOnly Property TimeUncertainty As Double
        Public ReadOnly Property Concentration As Double
        Public ReadOnly Property Row As Integer
        Public ReadOnly Property Observed As Boolean
    End Class

    ''' <summary>Dose in mg, time options in hours and supplied concentration in mg/L.</summary>
    Public NotInheritable Class NcaOptions
        Public Property Route As NcaRoute
        Public Property Integration As NcaIntegration = NcaIntegration.LinearUpLogDown
        Public Property Origin As NcaOrigin
        Public Property SuppliedC0 As Double?
        Public Property Dose As Double
        Public Property InfusionDuration As Double?
        Public Property TerminalRows As Integer()
        Public Property Cutoff As Double?
        Public Property PartialStart As Double?
        Public Property PartialEnd As Double?
        Public Property InfusionDurationUncertainty As Double
        Public Property CutoffUncertainty As Double
        Public Property PartialStartUncertainty As Double
        Public Property PartialEndUncertainty As Double
    End Class

    Public NotInheritable Class NcaMetric
        Friend Sub New(id As String, unit As String, value As Double?, unavailableStatus As String)
            Me.Id = id
            Me.Unit = unit
            Me.Value = NcaEngine.FiniteValue(value)
            Me.Status = If(Me.Value.HasValue, "available", unavailableStatus)
        End Sub

        Public ReadOnly Property Id As String
        Public ReadOnly Property Unit As String
        Public ReadOnly Property Value As Double?
        Public ReadOnly Property Status As String
    End Class

    Public NotInheritable Class NcaOriginEvaluation
        Friend Sub New(point As NcaPoint, status As String, ParamArray basisRows As Integer())
            Me.New(point, status, False, basisRows)
        End Sub

        Friend Sub New(point As NcaPoint, status As String, rejectsMeasuredAnchor As Boolean, ParamArray basisRows As Integer())
            Me.Point = point
            Me.Status = status
            Me.RejectsMeasuredAnchor = rejectsMeasuredAnchor
            Me.BasisRows = Array.AsReadOnly(basisRows)
        End Sub

        Public ReadOnly Property Point As NcaPoint
        Public ReadOnly Property Status As String
        Public ReadOnly Property BasisRows As IReadOnlyList(Of Integer)
        Friend ReadOnly Property RejectsMeasuredAnchor As Boolean
    End Class

    Public NotInheritable Class NcaInterval
        Friend Sub New(start As NcaPoint, finish As NcaPoint, method As NcaIntegration, fallback As String,
                       auc As Double?, aumc As Double?, cumulativeAuc As Double?, cumulativeAumc As Double?,
                       purpose As String, sourceStartRow As Integer, sourceEndRow As Integer, status As String)
            Me.Start = start
            Me.End = finish
            Me.Method = method
            Me.Fallback = fallback
            Me.Auc = auc
            Me.Aumc = aumc
            Me.CumulativeAuc = cumulativeAuc
            Me.CumulativeAumc = cumulativeAumc
            Me.Purpose = purpose
            Me.SourceStartRow = sourceStartRow
            Me.SourceEndRow = sourceEndRow
            Me.Status = status
        End Sub

        Public ReadOnly Property Start As NcaPoint
        Public ReadOnly Property [End] As NcaPoint
        Public ReadOnly Property Method As NcaIntegration
        Public ReadOnly Property Fallback As String
        Public ReadOnly Property Auc As Double?
        Public ReadOnly Property Aumc As Double?
        Public ReadOnly Property CumulativeAuc As Double?
        Public ReadOnly Property CumulativeAumc As Double?
        Public ReadOnly Property Purpose As String
        Public ReadOnly Property SourceStartRow As Integer
        Public ReadOnly Property SourceEndRow As Integer
        Public ReadOnly Property Status As String
        Public ReadOnly Property IsPartial As Boolean
            Get
                Return Purpose = "partial"
            End Get
        End Property
    End Class

    Public NotInheritable Class NcaTerminalCandidate
        Friend Sub New(firstRow As Integer, lastRow As Integer, count As Integer, status As String,
                       slope As Double?, adjusted As Double?)
            Me.FirstRow = firstRow
            Me.LastRow = lastRow
            Me.PointCount = count
            Me.Status = status
            Me.Slope = slope
            Me.AdjustedRSquared = adjusted
        End Sub

        Public ReadOnly Property FirstRow As Integer
        Public ReadOnly Property LastRow As Integer
        Public ReadOnly Property PointCount As Integer
        Public ReadOnly Property Status As String
        Public ReadOnly Property Slope As Double?
        Public ReadOnly Property AdjustedRSquared As Double?
    End Class

    Public NotInheritable Class NcaTerminal
        Friend Sub New(status As String, rows As Integer(), candidates As List(Of NcaTerminalCandidate),
                       Optional slope As Double? = Nothing, Optional intercept As Double? = Nothing,
                       Optional rSquared As Double? = Nothing, Optional adjusted As Double? = Nothing,
                       Optional fittedLast As Double? = Nothing)
            Me.Status = status
            Me.Rows = Array.AsReadOnly(rows)
            Me.Candidates = candidates.AsReadOnly()
            Me.Slope = slope
            Me.Intercept = intercept
            Me.RSquared = rSquared
            Me.AdjustedRSquared = adjusted
            Me.FittedLast = fittedLast
            If slope.HasValue AndAlso status = "available" Then
                LambdaZ = -slope.Value
                HalfLife = NcaEngine.FiniteValue(Math.Log(2.0) / LambdaZ.Value)
            End If
        End Sub

        Public ReadOnly Property Status As String
        Public ReadOnly Property Rows As IReadOnlyList(Of Integer)
        Public ReadOnly Property Candidates As IReadOnlyList(Of NcaTerminalCandidate)
        Public ReadOnly Property CandidateCount As Integer
            Get
                Return Candidates.Count
            End Get
        End Property
        Public ReadOnly Property Slope As Double?
        Public ReadOnly Property Intercept As Double?
        Public ReadOnly Property RSquared As Double?
        Public ReadOnly Property AdjustedRSquared As Double?
        Public ReadOnly Property LambdaZ As Double?
        Public ReadOnly Property HalfLife As Double?
        Public ReadOnly Property FittedLast As Double?
    End Class

    Public NotInheritable Class NcaResult
        Friend Sub New(originPoint As NcaPoint, originStatus As String, intervals As List(Of NcaInterval),
                       terminal As NcaTerminal, metrics As List(Of NcaMetric), infusionEnd As Double?, infusionRate As Double?,
                       infusionEndStatus As String, originBasisRows As IReadOnlyList(Of Integer), peakRow As Integer?, lastRow As Integer?,
                       infusionEndPoint As NcaPoint)
            Me.OriginPoint = originPoint
            Me.OriginStatus = originStatus
            Me.Intervals = intervals.AsReadOnly()
            Me.Terminal = terminal
            Me.Metrics = metrics.AsReadOnly()
            Me.InfusionEnd = infusionEnd
            Me.InfusionRate = infusionRate
            Me.InfusionEndStatus = infusionEndStatus
            Me.InfusionEndPoint = infusionEndPoint
            Me.OriginBasisRows = originBasisRows
            Me.PeakRow = peakRow
            Me.LastRow = lastRow
        End Sub

        Public ReadOnly Property OriginPoint As NcaPoint
        Public ReadOnly Property OriginStatus As String
        Public ReadOnly Property Intervals As IReadOnlyList(Of NcaInterval)
        Public ReadOnly Property Terminal As NcaTerminal
        Public ReadOnly Property Metrics As IReadOnlyList(Of NcaMetric)
        Public ReadOnly Property InfusionEnd As Double?
        Public ReadOnly Property InfusionRate As Double?
        Public ReadOnly Property InfusionEndStatus As String
        Public ReadOnly Property InfusionEndPoint As NcaPoint
        Public ReadOnly Property OriginBasisRows As IReadOnlyList(Of Integer)
        Public ReadOnly Property PeakRow As Integer?
        Public ReadOnly Property LastRow As Integer?
    End Class
End Namespace
