Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.nonparametric

Imports System.Collections.Generic
Imports System.Linq
Imports System.Threading



    ''' <summary>
    ''' Host-neutral application result for the Kruskal-Wallis workflow.
    ''' </summary>
    Public Class KruskalWallisApplicationResult

        Public Sub New(tables As List(Of Global.BESHStatNG.Core.ResultTableOutputModel),
                       hStatistic As Double,
                       tieCorrectedHStatistic As Double,
                       pValue As Double,
                       tieCorrectedPValue As Double,
                       groupNames As String(),
                       groupCounts As Integer())
            If tables Is Nothing OrElse tables.Count = 0 Then
                Throw New ArgumentException("At least one Kruskal-Wallis result table is required.", NameOf(tables))
            End If

            Me.Tables = tables
            Me.HStatistic = hStatistic
            Me.TieCorrectedHStatistic = tieCorrectedHStatistic
            Me.PValue = pValue
            Me.TieCorrectedPValue = tieCorrectedPValue
            Me.GroupNames = If(groupNames, Array.Empty(Of String)())
            Me.GroupCounts = If(groupCounts, Array.Empty(Of Integer)())
        End Sub

        Public ReadOnly Property Tables As List(Of Global.BESHStatNG.Core.ResultTableOutputModel)
        Private _primaryTables As List(Of Global.BESHStatNG.Core.ResultTableOutputModel)
        Public ReadOnly Property PrimaryTables As List(Of Global.BESHStatNG.Core.ResultTableOutputModel)
            Get
                Return If(_primaryTables, Tables).ToList()
            End Get
        End Property
        Public ReadOnly Property Supplements As GroupedAnalysisSupplementaryResult
            Get
                Return _supplements
            End Get
        End Property
        Private _supplements As GroupedAnalysisSupplementaryResult
        Private _postHoc As KruskalWallisPostHocResult
        Public ReadOnly Property PostHoc As KruskalWallisPostHocResult
            Get
                Return _postHoc
            End Get
        End Property

        Private _groupKeys As IReadOnlyList(Of String) = Array.Empty(Of String)()
        Public ReadOnly Property GroupKeys As IReadOnlyList(Of String)
            Get
                Return _groupKeys
            End Get
        End Property

        Friend Sub Complete(supplements As GroupedAnalysisSupplementaryResult,
                            postHoc As KruskalWallisPostHocResult, groupKeys As IReadOnlyList(Of String))
            If _supplements IsNot Nothing Then Throw New InvalidOperationException("KW preparation is already complete.")
            _primaryTables = Tables.ToList()
            _supplements = supplements
            _postHoc = postHoc
            _groupKeys = groupKeys
            supplements.CapturePlots(Nothing)
            Tables.AddRange(supplements.AppendTables(Array.Empty(Of Global.BESHStatNG.Core.ResultTableOutputModel)()))
        End Sub

        Public ReadOnly Property Table As Global.BESHStatNG.Core.ResultTableOutputModel
            Get
                Return Tables(0)
            End Get
        End Property

        Public ReadOnly Property HStatistic As Double
        Public ReadOnly Property TieCorrectedHStatistic As Double
        Public ReadOnly Property PValue As Double
        Public ReadOnly Property TieCorrectedPValue As Double
        Public ReadOnly Property GroupNames As String()
        Public ReadOnly Property GroupCounts As Integer()
        Friend Iterator Function PostHocWarnings() As IEnumerable(Of AnalysisWarning)
            If PostHoc Is Nothing Then Return
            If Not Double.IsNaN(TieCorrectedHStatistic) AndAlso TieCorrectedPValue = 0.0 Then
                Yield New AnalysisWarning("kruskal-wallis.omnibus.underflow",
                    "The tie-corrected omnibus probability is below the representable numeric range.")
            ElseIf Double.IsNaN(TieCorrectedPValue) Then
                Yield New AnalysisWarning("kruskal-wallis.omnibus.undefined", "Tie-corrected omnibus inference is undefined.")
            End If
            If PostHoc.FamilyReason IsNot Nothing Then
                Yield New AnalysisWarning("kruskal-wallis.post-hoc.family-unavailable", PostHoc.FamilyReason, "options.postHoc")
            End If
            If PostHoc.Pairs.Any(Function(pair) pair.UnavailableReason IsNot Nothing) Then
                Yield New AnalysisWarning("kruskal-wallis.post-hoc.pairs-unavailable",
                    "Some pairwise probabilities are unavailable. See the post hoc table for details.", "options.postHoc")
            End If
        End Function
    End Class

    ''' <summary>Shared orchestration for the omnibus test, selected post hoc family and grouped supplements.</summary>
    Public NotInheritable Class KruskalWallisApplicationService

        Private Sub New()
        End Sub

        Public Shared Function Run(input As SpreadsheetRangeData) As KruskalWallisApplicationResult
            Return Run(SourcedGroupedNumericData.FromLegacyRange(input), Nothing)
        End Function

        Public Shared Function Run(input As SpreadsheetRangeData,
                                   options As KruskalWallisAnalysisOptions) As KruskalWallisApplicationResult
            Return Run(input, options, CancellationToken.None)
        End Function

        Public Shared Function Run(input As SpreadsheetRangeData, options As KruskalWallisAnalysisOptions,
                                   cancellation As CancellationToken) As KruskalWallisApplicationResult
            cancellation.ThrowIfCancellationRequested()
            Return Run(SourcedGroupedNumericData.FromLegacyRange(input), options, cancellation)
        End Function

        Public Shared Function Run(grouped As GroupedNumericData) As KruskalWallisApplicationResult
            Return Run(grouped, Nothing)
        End Function

        Public Shared Function Run(grouped As GroupedNumericData,
                                   options As KruskalWallisAnalysisOptions) As KruskalWallisApplicationResult
            Return Run(grouped, options, CancellationToken.None)
        End Function

        Public Shared Function Run(grouped As GroupedNumericData, options As KruskalWallisAnalysisOptions,
                                   cancellation As CancellationToken) As KruskalWallisApplicationResult
            If grouped Is Nothing Then Throw New ArgumentNullException(NameOf(grouped))
            If Not cancellation.CanBeCanceled AndAlso options IsNot Nothing Then cancellation = options.PreparationCancellation
            cancellation.ThrowIfCancellationRequested()

            Dim safeOptions As KruskalWallisAnalysisOptions = NormalizeOptions(options)
            Dim sourced = TryCast(grouped, SourcedGroupedNumericData)
            Dim snapshot As New AssumptionReportInput(grouped.Groups, grouped.GroupNames, SourcedGroupedNumericData.SourcesOf(grouped),
                                                     If(sourced Is Nothing, Nothing, sourced.GroupKeys))
            AnovaWorkflowPolicy.ValidateGroupedInput(snapshot)
            Dim names = snapshot.Names
            Dim groups = snapshot.Groups
            Dim counts = groups.Select(Function(g) g.Length).ToArray()
            Dim model As New KruskallWalis(groups, names)
            Dim testResult = model.compute(cancellation)
            Dim postHoc As KruskalWallisPostHocResult = Nothing

            If safeOptions.PostHoc IsNot Nothing Then
                postHoc = model.Compare(safeOptions.PostHoc, safeOptions.Alpha, cancellation)
            ElseIf safeOptions.IncludeDunnComparisons Then
                model.MCP(safeOptions.Alpha, cancellation)
            End If

            Dim outputTables = model.wrapResults(postHoc IsNot Nothing).Select(Function(table) table.ToOutputModel()).ToList()
            If postHoc IsNot Nothing Then
                KruskalWallisPostHocReport.ProjectOmnibusProbabilities(outputTables(0))
                If postHoc.Options.Method <> KruskalWallisPostHocMethod.None Then
                    outputTables.Add(KruskalWallisPostHocReport.Build(postHoc, names, counts, cancellation))
                End If
            End If

            Dim result As New KruskalWallisApplicationResult(
                outputTables,
                testResult.TestStatistics1,
                testResult.TestStatistics2,
                testResult.Pvalue,
                testResult.Pvalue2,
                names,
                counts)
            Dim workflow As New AnovaGroupedWorkflowOptions(SpreadsheetAnalysisKind.KruskalWallis, alpha:=safeOptions.Alpha,
                dunn:=safeOptions.IncludeDunnComparisons, homogeneity:=safeOptions.Homogeneity,
                descriptive:=safeOptions.IncludeDescriptive, boxSummary:=safeOptions.IncludeBoxPlot)
            result.Complete(GroupedAnalysisSupplementaryResult.Prepare(snapshot, workflow, cancellation), postHoc, snapshot.GroupKeys)
            Return result
        End Function

        Private Shared Function NormalizeOptions(options As KruskalWallisAnalysisOptions) As KruskalWallisAnalysisOptions
            Dim source As KruskalWallisAnalysisOptions = If(options, New KruskalWallisAnalysisOptions())
            Dim safeAlpha As Double = source.Alpha

            If Double.IsNaN(safeAlpha) OrElse Double.IsInfinity(safeAlpha) OrElse
               safeAlpha <= 0.0 OrElse safeAlpha >= 1.0 Then
                safeAlpha = 0.05
            End If

            Return New KruskalWallisAnalysisOptions With {
                .IncludeDunnComparisons = source.IncludeDunnComparisons,
                .PostHoc = source.PostHoc,
                .Homogeneity = source.Homogeneity, .IncludeDescriptive = source.IncludeDescriptive, .IncludeBoxPlot = source.IncludeBoxPlot,
                .Alpha = safeAlpha
            }
        End Function
    End Class
