Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.CausalInference


    Public Enum PsmUdfTableKind
        Unknown
        RunSummary
        Options
        ImportSummary
        SampleSize
        ScoreModel
        RowAudit
        Matches
        MatchedData
        Balance
        Effect
        DoublyRobust
        WeightDiagnostics
        OverlapSummary
        OverlapBins
        LovePlot
        Subclass
        CemStrata
        CemWeights
        Warnings
        RefitScores
        Bootstrap
        BootstrapDraws
    End Enum

    Public NotInheritable Class UdfPsmDataPreparation
        Private Sub New()
        End Sub

        Public Shared Function CreateFitOptionsPrepared() As PsmComprehensiveFitOptions
            Dim fitOptions As New PsmComprehensiveFitOptions()
            fitOptions.StandardOptions = New PsmOptions()
            Return fitOptions
        End Function

        Public Shared Function CompleteFitOptionsPrepared(fitOptions As PsmComprehensiveFitOptions) As PsmComprehensiveFitOptions
            UdfPsmPreparation.NormalizeFitOptions(fitOptions)
            PsmMethodCapabilities.ValidateFitOptions(fitOptions)
            Return fitOptions
        End Function

        Public Shared Function ResolveTableKindPrepared(requested As String) As PsmUdfTableKind
            Dim name As String = PropensityScoreUDFsOptions.NormalizeOptionKey(requested)
            If name = "refitscores" Then Return PsmUdfTableKind.RefitScores
            If name = "bootstrap" Then Return PsmUdfTableKind.Bootstrap
            If name = "bootstrapdraws" Then Return PsmUdfTableKind.BootstrapDraws
            Select Case LegacyUdfText.CaseToken(name, New String() {"summary", "runsummary", "options", "import", "dataimport", "sample", "samplesize", "samplesizesummary", "scoremodel", "model", "scores", "audit", "rowaudit", "weights", "matches", "matchedpairs", "matcheddata", "matcheddataset", "balance", "diagnostics", "effect", "effects", "dr", "aipw", "doublyrobust", "weightdiagnostics", "overlap", "overlapsummary", "overlapbins", "overlaphistogram", "loveplot", "loveplotdata", "subclasses", "subclassification", "cemstrata", "cemweights", "warnings"})
                Case "summary", "runsummary"
                    Return PsmUdfTableKind.RunSummary
                Case "options"
                    Return PsmUdfTableKind.Options
                Case "import", "dataimport"
                    Return PsmUdfTableKind.ImportSummary
                Case "sample", "samplesize", "samplesizesummary"
                    Return PsmUdfTableKind.SampleSize
                Case "scoremodel", "model"
                    Return PsmUdfTableKind.ScoreModel
                Case "scores", "audit", "rowaudit", "weights"
                    Return PsmUdfTableKind.RowAudit
                Case "matches", "matchedpairs"
                    Return PsmUdfTableKind.Matches
                Case "matcheddata", "matcheddataset"
                    Return PsmUdfTableKind.MatchedData
                Case "balance", "diagnostics"
                    Return PsmUdfTableKind.Balance
                Case "effect", "effects"
                    Return PsmUdfTableKind.Effect
                Case "dr", "aipw", "doublyrobust"
                    Return PsmUdfTableKind.DoublyRobust
                Case "weightdiagnostics"
                    Return PsmUdfTableKind.WeightDiagnostics
                Case "overlap", "overlapsummary"
                    Return PsmUdfTableKind.OverlapSummary
                Case "overlapbins", "overlaphistogram"
                    Return PsmUdfTableKind.OverlapBins
                Case "loveplot", "loveplotdata"
                    Return PsmUdfTableKind.LovePlot
                Case "subclasses", "subclassification"
                    Return PsmUdfTableKind.Subclass
                Case "cemstrata"
                    Return PsmUdfTableKind.CemStrata
                Case "cemweights"
                    Return PsmUdfTableKind.CemWeights
                Case "warnings"
                    Return PsmUdfTableKind.Warnings
                Case Else
                    Return PsmUdfTableKind.Unknown
            End Select
        End Function

        Public Shared Function BuildImportSummaryPrepared(rows As IList(Of Object())) As Object(,)
            Dim table(rows.Count, 1) As Object
            table(0, 0) = "Item"
            table(0, 1) = "Value"
            For i As Integer = 0 To rows.Count - 1
                table(i + 1, 0) = rows(i)(0)
                table(i + 1, 1) = rows(i)(1)
            Next
            Return table
        End Function

        Public Shared Function BuildModelNamesPrepared(treatmentKey As String, covariateNames() As String, p As Integer) As String()
            Dim modelNames(p) As String
            modelNames(0) = treatmentKey
            For j As Integer = 0 To p - 1
                modelNames(j + 1) = covariateNames(j)
            Next
            Return modelNames
        End Function

        Public Shared Function BuildModelInputPrepared(treatmentCol(,) As Object, covariateMatrix(,) As Object, n As Integer, p As Integer) As Object(,)
            Dim modelInput(n - 1, p) As Object
            For i As Integer = 0 To n - 1
                modelInput(i, 0) = treatmentCol(i, 0)
                For j As Integer = 0 To p - 1
                    modelInput(i, j + 1) = covariateMatrix(i, j)
                Next
            Next
            Return modelInput
        End Function


        ''' <summary>Selects existing Core table builders; never owns fitting, handles or caches.</summary>
        Public Shared Function BuildNamedTable(result As PsmComprehensiveResult, fitOptions As PsmComprehensiveFitOptions,
                                              readInput As Func(Of PsmInputData), readRowIds As Func(Of Integer()),
                                              requested As String, readImportSummary As Func(Of Object(,))) As Object(,)
            Dim name As Global.BESHStatNG.Excel.Common.PsmUdfTableKind = Global.BESHStatNG.Excel.Common.UdfPsmDataPreparation.ResolveTableKindPrepared(requested)
            Select Case name
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.RunSummary
                    Return PsmComprehensiveTables.RunSummaryTable(result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Options
                    Return PsmFrontEndTables.OptionsTable(fitOptions)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.ImportSummary
                    Return readImportSummary()
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.SampleSize
                    Return PsmFrontEndTables.SampleSizeTable(result.Result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.ScoreModel
                    Return PsmBackendTables.ScoreModelTable(result.Result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.RowAudit
                    Return PsmFrontEndTables.RowLevelAuditTable(readInput(), result.Result, readRowIds())
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Matches
                    Return PsmBackendTables.MatchesTable(result.Result, readInput(), readRowIds())
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.MatchedData
                    Return PsmFrontEndTables.MatchedDatasetTable(readInput(), result.Result, readRowIds())
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Balance
                    Return PsmBackendTables.BalanceTable(result.Result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Effect
                    Return PsmBackendTables.EffectTable(result.Result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.DoublyRobust
                    Return PsmAdvancedTables.DoublyRobustEffectTable(result.DoublyRobustResult)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.WeightDiagnostics
                    Return PsmAdvancedTables.WeightDiagnosticsTable(result.WeightDiagnostics)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.OverlapSummary
                    Return PsmAdvancedTables.OverlapSummaryTable(result.OverlapDiagnostics)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.OverlapBins
                    Return PsmAdvancedTables.OverlapBinsTable(result.OverlapDiagnostics)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.LovePlot
                    Return PsmAdvancedTables.LovePlotTable(result.LovePlotRows)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Subclass
                    Return PsmFrontEndTables.SubclassTable(result.Result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.CemStrata
                    Return PsmAdvancedMatchingTables.CoarsenedExactStrataTable(result.CoarsenedExactResult)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.CemWeights
                    Return PsmAdvancedMatchingTables.CoarsenedExactWeightsTable(readInput(), result.CoarsenedExactResult, readRowIds())
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Warnings
                    Return PsmComprehensiveTables.WarningsTable(result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.RefitScores
                    Return PsmFormattedResultTables.RefitScoreAudit(result.Result, readRowIds())
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.Bootstrap
                    Return PsmBootstrapWorksheetTables.Summary(result)
                Case Global.BESHStatNG.Excel.Common.PsmUdfTableKind.BootstrapDraws
                    Return PsmBootstrapWorksheetTables.Draws(result)
                Case Else
                    Return PsmResult.EmptyTable("Unknown PSM table: " & If(requested, String.Empty))
            End Select
        End Function

    End Class
