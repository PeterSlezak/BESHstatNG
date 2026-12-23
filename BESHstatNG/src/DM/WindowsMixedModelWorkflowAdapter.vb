Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.AppInfrastructure
Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.CompilerServices
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.regression, BESHStatNG.regression

''' <summary>Post-acquisition bridge; no form construction, fitting, callbacks or writer.
''' Original Core blocks are immutable snapshots and are reused without copying X/Z again.</summary>
Public NotInheritable Class WindowsMixedModelWorkflowAdapter
    Private Sub New()
    End Sub
    Private NotInheritable Class AttachedTables
        Public Tables As New List(Of ResultTable)
    End Class
    Private Shared ReadOnly SupplementalTables As New ConditionalWeakTable(Of MixedModelResult, AttachedTables)
    ' Preserve the existing Core additional-table list and its original insertion point.
    ' Track only table identities, with a weak fit key; never retain X/Z or a KR workspace.
    Public Shared Sub ApplySupplemental(result As MixedModelResult, report As MixedModelSupplementalReport)
        If result Is Nothing OrElse report Is Nothing Then Return
        SyncLock result
            Dim attached = SupplementalTables.GetValue(result, Function(key) New AttachedTables())
            If result.AdditionalResultTables Is Nothing Then result.AdditionalResultTables = New List(Of ResultTable)
            Dim position = result.AdditionalResultTables.Count
            For Each table In attached.Tables
                Dim index = result.AdditionalResultTables.IndexOf(table)
                If index >= 0 Then
                    position = Math.Min(position, index)
                    result.AdditionalResultTables.RemoveAt(index)
                End If
            Next
            attached.Tables = report.LegacyTables()
            result.AdditionalResultTables.InsertRange(position, attached.Tables)
        End SyncLock
    End Sub
    Public Shared Sub LogPostEstimation(notice As MixedModelPostEstimationNotice)
        If notice.IsWarning Then
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Warn(notice.Message)
        Else
            Global.BESHStatNG.Core.AppInfrastructure.CoreServices.Logger.Debug(notice.Message)
        End If
    End Sub
    ''' <summary>Validates the captured request/result join before any workbook is created.
    ''' Host error/log ownership stays here; mapping and detached output belong to Common.</summary>
    Public Shared Function PrepareDataSheet(request As MixedModelWorkflowRequest, result As MixedModelResult,
                                            residuals As Boolean) As MixedModelObservationSheet
        Dim prepared = MixedModelObservationPolicy.Prepare(request, result, residuals)
        If Not prepared.Available Then
            Dim message = String.Join("; ", prepared.Diagnostics.Select(Function(d) d.Code & ": " & d.Message))
            CoreServices.Errors.LogAndThrow(New InvalidOperationException(message))
        End If
        For Each diagnostic In prepared.Diagnostics
            If Not diagnostic.Blocking Then CoreServices.Logger.Warn(diagnostic.Code & ": " & diagnostic.Message)
        Next
        Return prepared
    End Function

    Private Shared Function Snapshot(raw As DataObj, blocks As MixedModelBlockData, subjects() As Object) As MixedModelWorkflowData
        Dim evidence = ExcelDnaDataImporter.GetPhysicalImportEvidence(raw.CoreTable)
        Return MixedModelWorkflowData.FromAcquiredBlocks(blocks, raw.RowIds, subjects, If(evidence Is Nothing, Nothing, evidence.Data))
    End Function
    Public Shared Function CaptureMMRM(raw As DataObj, blocks As MixedModelBlockData, subjects() As Object,
                                       response As String, subject As String, visit As String, fixedNames() As String,
                                       effects As RegressionEffectModel, fixedText As String, options As MixedModelWorkflowOptions) As MixedModelWorkflowRequest
        Return New MixedModelWorkflowRequest(MixedModelWorkflowKind.MMRM, Snapshot(raw, blocks, subjects),
            RegressionDesignCore.GetCoefBaseName(response), RegressionDesignCore.GetCoefBaseName(subject), RegressionDesignCore.GetCoefBaseName(visit),
            fixedNames, Nothing, effects, Nothing, fixedText, String.Empty, options, response, subject, visit)
    End Function
    Public Shared Function CaptureLMM(raw As DataObj, blocks As MixedModelBlockData, subjects() As Object,
                                      response As String, subject As String, visit As String, fixedNames() As String, randomNames() As String,
                                      fixedEffects As RegressionEffectModel, randomEffects As RegressionEffectModel,
                                      fixedText As String, randomText As String, options As MixedModelWorkflowOptions) As MixedModelWorkflowRequest
        Return New MixedModelWorkflowRequest(MixedModelWorkflowKind.LMM, Snapshot(raw, blocks, subjects),
            RegressionDesignCore.GetCoefBaseName(response), RegressionDesignCore.GetCoefBaseName(subject),
            If(String.IsNullOrWhiteSpace(visit), String.Empty, RegressionDesignCore.GetCoefBaseName(visit)),
            fixedNames, randomNames, fixedEffects, randomEffects, fixedText, randomText, options, response, subject, visit)
    End Function
End Class

' Capture both native preferences once for this command. A missing capture is a caller error.
Friend NotInheritable Class MixedModelWorksheetLimits
    Friend ReadOnly Property InputCells As Long?
    Friend ReadOnly Property OutputCells As Long?
    Friend ReadOnly Property NumberFormat As String
    Private ReadOnly ownerThread As Integer

    Friend Sub New(inputCells As Long?, outputCells As Long?, numberFormat As String)
        Me.InputCells = inputCells
        Me.OutputCells = outputCells
        Me.NumberFormat = numberFormat
        ownerThread = Environment.CurrentManagedThreadId
    End Sub

    Friend Shared Function Capture() As MixedModelWorksheetLimits
        Dim settings = Global.BESHStatNG.AppInfrastructure.AppGlobals.GetCurrentSettings()
        Return New MixedModelWorksheetLimits(settings.WorksheetInputCells, settings.WorksheetOutputCells,
            PValuePresentation.BuildExcelNumberFormat(settings.PValuePresentation))
    End Function

    Friend Sub VerifySettings(Optional verifyOutput As Boolean = True)
        If ownerThread <> Environment.CurrentManagedThreadId Then
            Throw New InvalidOperationException("Worksheet publication requires the Excel owner thread.")
        End If
        Dim current = Global.BESHStatNG.AppInfrastructure.AppGlobals.GetCurrentSettings()
        If Not Nullable.Equals(InputCells, current.WorksheetInputCells) OrElse
           (verifyOutput AndAlso Not Nullable.Equals(OutputCells, current.WorksheetOutputCells)) Then
            Throw New InvalidOperationException("Worksheet limits changed during calculation. Run again from the original selection.")
        End If
    End Sub

    Friend Function ConfirmInput(owner As System.Windows.Forms.IWin32Window, source As WindowsImportOperation,
                                 observations As Integer) As Boolean
        If String.IsNullOrEmpty(source.InputWarning) Then Return True
        source.InputWarning &= $" {observations} observations remain after worksheet import. " &
            "Subject histories may be incomplete. Preparation may exclude additional observations. " &
            "Truncating ordered data can change estimates, tests and confidence intervals."
        Return System.Windows.Forms.MessageBox.Show(owner, source.InputWarning, "Input truncated",
            System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning) =
            System.Windows.Forms.DialogResult.OK
    End Function
End Class

' The observation, model and trace reports form a single ordered publication.
' Each sheet retains its original layout. A sheet with no retained positions is omitted.
Friend NotInheritable Class MixedModelWorkbookOutput
    Private Sub New()
    End Sub

    Friend Shared Function Prepare(modelName As String, headers As String(), values As Object(,),
                                   tables As IEnumerable(Of ResultTable), trace As Object(,),
                                   blankRowsBetweenTables As Integer, alpha As Double) As DeferredWorksheetWorkbook
        Dim report As New DeferredWorksheetWorkbook
        Dim data = report.Add("Data")
        data.AutoFitCompleteReport = True
        data.write(headers)
        If values.Length > 0 Then data.write(values)

        Dim model = report.Add(modelName)
        model.AutoFitCompleteReport = True
        model.HighlightAlpha = alpha
        For Each table In tables
            If table Is Nothing OrElse table.ToOutputModel().RowCount = 0 OrElse table.ToOutputModel().ColumnCount = 0 Then Continue For
            If model.RowID > 1 Then model.shiftRowPointer(blankRowsBetweenTables)
            model.write(table)
        Next
        If trace IsNot Nothing AndAlso trace.Length > 0 Then
            Dim traceSheet = report.Add(modelName & " Trace")
            traceSheet.AutoFitCompleteReport = True
            traceSheet.write(trace)
        End If
        Return report
    End Function
End Class
