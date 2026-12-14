Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core

Public NotInheritable Class NormalityDistributionCheck
    Private Sub New(series As NormalPlotSeriesData, detrended As DetrendedNormalPlotSpec,
                    sources As IEnumerable(Of UnivariateObservationSource), descriptive As AssumptionTableSpecification)
        Me.Ordinary = series
        Me.Detrended = detrended
        Me.Sources = Array.AsReadOnly(sources.ToArray())
        Me.Descriptive = descriptive
    End Sub

    Public ReadOnly Property Ordinary As NormalPlotSeriesData
    Public ReadOnly Property Detrended As DetrendedNormalPlotSpec
    Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
    Public ReadOnly Property Descriptive As AssumptionTableSpecification

    Public Shared Function Prepare(normality As NormalityAnalysisResult, groupIndex As Integer, scoreMethod As String, lineMethod As String,
                                   ordinary As Boolean, detrended As Boolean, descriptive As Boolean,
                                   Optional cancellation As CancellationToken = Nothing) As NormalityDistributionCheck
        If normality Is Nothing Then Throw New ArgumentNullException(NameOf(normality))
        If Not ordinary AndAlso Not detrended AndAlso Not descriptive Then Throw New ArgumentException("Choose a distribution check output.")
        Dim admitted = normality.Input.Groups
        If groupIndex < 0 OrElse groupIndex >= admitted.Length Then Throw New ArgumentOutOfRangeException(NameOf(groupIndex))
        Dim group = admitted(groupIndex)
        If (ordinary OrElse detrended) AndAlso group.Length > KolmogorovSmirnovPlotSpec.MaximumPoints Then
            Throw New ArgumentException("The selected series exceeds the bounded distribution-check size.")
        End If
        cancellation.ThrowIfCancellationRequested()
        Dim series = If(ordinary OrElse detrended, NormalPlotSeriesData.Compute(group, scoreMethod, lineMethod), Nothing)
        Dim deviations = If(detrended, DetrendedNormalPlotSpec.Build(DetrendedNormalPlot.Build(series)), Nothing)
        Dim summary As AssumptionTableSpecification = Nothing
        If descriptive Then
            Dim groupInput As New AssumptionReportInput({group}, {normality.Input.Names(groupIndex)})
            Dim report = AssumptionReportPolicy.Build(groupInput, New AssumptionReportOptions(AssumptionReportKind.Descriptive), cancellation)
            report.ThrowIfFailed()
            summary = report.Tables(0)
        End If
        cancellation.ThrowIfCancellationRequested()
        Return New NormalityDistributionCheck(If(ordinary, series, Nothing), deviations,
            normality.Input.Sources.Where(Function(item) item.GroupIndex = groupIndex), summary)
    End Function
End Class
