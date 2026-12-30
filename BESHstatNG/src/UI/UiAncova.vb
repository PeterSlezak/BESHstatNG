Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports InteropExcel = Microsoft.Office.Interop.Excel

Public Class UiAncova
    Private ReadOnly reportSession As New WorksheetReportSession
    Private request As CancellationTokenSource
    Private revision As Long
    Private loading As Boolean = True
    Private columnsFor As String
    Private retainedRange As InteropExcel.Range
    Private ReadOnly plotColumns As New List(Of Integer)
    Friend Property InputConsent As Func(Of String, Boolean)
    Friend Property ExtractConsent As Func(Of String, Boolean)
    Friend Property OverwriteConsent As Func(Of Boolean)
    ' Lets the managed host probe hold the worker before evaluation.
    Friend Property BeforeEvaluation As Action

    Public Sub New()
        InitializeComponent()
        Tag = HelpTopic.Ancova
        Me.WireHelp(btnHelp)
        inputRange.ExcelConnector = AppGlobals.app
        outputRange.ExcelConnector = AppGlobals.app
        cboDesign.Items.AddRange({"One-way", "Two-way crossed (A × B)", "Two-way additive (A + B)"})
        cboSS.Items.AddRange({"Type I", "Type II", "Type III"})
        cboAdjustment.Items.AddRange({"Holm", "Bonferroni", "Unadjusted"})
        cboDestination.Items.AddRange({"Output range", "New worksheet", "New workbook"})
        txtAlpha.Text = AppGlobals.DefaultAlpha.ToString("R", CultureInfo.CurrentCulture)
        cboDesign.SelectedIndex = 0
        cboSS.SelectedIndex = 2
        cboAdjustment.SelectedIndex = 0
        cboDestination.SelectedIndex = 1
        Me.AcceptButton = btnCompute
        Me.CancelButton = btnCancel
        loading = False
        OptionChanged(Me, Global.System.EventArgs.Empty)
    End Sub

    Private Sub InputChanged(sender As Object, e As Global.System.EventArgs) Handles chkHeadings.CheckedChanged
        If loading Then Return
        columnsFor = Nothing
        cboY.Items.Clear()
        cboA.Items.Clear()
        cboB.Items.Clear()
        cboLabel.Items.Clear()
        gridCovariates.Rows.Clear()
        cboPlotCovariate.Items.Clear()
        plotColumns.Clear()
        cboPlotCovariate.Enabled = False
        InvalidateResult()
    End Sub

    Private Sub LoadColumns(sender As Object, e As Global.System.EventArgs) Handles btnReadColumns.Click
        Try
            Dim source = inputRange.ResolveInputRange()
            Dim shape = ExcelDnaSharedApplicationAdapter.ToRangeReference(source)
            Dim headings As IReadOnlyList(Of SpreadsheetCellValue) = Array.Empty(Of SpreadsheetCellValue)()
            If chkHeadings.Checked Then
                Using WindowsWorksheetIo.BeginCommand()
                    headings = ExcelDnaSharedApplicationAdapter.ReadHeadingPrefix(source)
                End Using
            End If
            loading = True
            Try
                For Each control In {cboY, cboA, cboB, cboLabel}
                    control.Items.Clear()
                Next
                gridCovariates.Rows.Clear()
                cboLabel.Items.Add("(Worksheet row)")
                For i = 0 To shape.ColumnCount - 1
                    Dim raw = If(i < headings.Count, headings(i), Nothing)
                    Dim name = ""
                    If raw IsNot Nothing Then
                        If raw.Kind = SpreadsheetCellKind.Text Then name = raw.TextValue
                        If raw.Kind = SpreadsheetCellKind.Number Then name = raw.NumberValue.ToString(CultureInfo.CurrentCulture)
                    End If
                    Dim letter = SpreadsheetRangeAddress.ColumnLetters(shape.StartColumn + i)
                    Dim display = If(String.IsNullOrWhiteSpace(name), letter, $"{letter} — {name}")
                    For Each control In {cboY, cboA, cboB, cboLabel}
                        control.Items.Add(display)
                    Next
                    gridCovariates.Rows.Add(False, display, "")
                Next
                cboLabel.SelectedIndex = 0
                RefreshPlotCovariates()
                columnsFor = inputRange.InputAddress()
            Finally
                loading = False
            End Try
            InvalidateResult()
            txtSummary.Text = $"{shape.QualifiedAddress}{Environment.NewLine}{shape.ColumnCount} worksheet columns available. Choose the model roles."
            If chkHeadings.Checked AndAlso headings.Count < shape.ColumnCount Then
                txtSummary.AppendText($"{Environment.NewLine}Input allowed {headings.Count} headings to be read. Other columns are shown by worksheet letter.")
            End If
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse
            TypeOf ex Is Runtime.InteropServices.COMException
            txtSummary.Text = ex.Message
        End Try
    End Sub

    Private Sub OptionChanged(sender As Object, e As Global.System.EventArgs) Handles cboY.SelectedIndexChanged, cboA.SelectedIndexChanged,
        cboB.SelectedIndexChanged, cboLabel.SelectedIndexChanged, cboDesign.SelectedIndexChanged, cboSS.SelectedIndexChanged,
        cboAdjustment.SelectedIndexChanged, chkSkip.CheckedChanged, chkSlopes.CheckedChanged, txtAlpha.TextChanged,
        chkMarginal.CheckedChanged, chkSimple.CheckedChanged, chkCells.CheckedChanged, chkSlopePairs.CheckedChanged,
        chkJN.CheckedChanged, chkCoefficients.CheckedChanged, chkResiduals.CheckedChanged, chkMeansChart.CheckedChanged,
        chkFitChart.CheckedChanged, chkResidualChart.CheckedChanged, cboPlotCovariate.SelectedIndexChanged
        If loading Then Return
        Dim twoWay = cboDesign.SelectedIndex > 0
        cboB.Enabled = twoWay
        chkSimple.Enabled = twoWay
        chkCells.Enabled = twoWay
        chkSlopePairs.Enabled = chkSlopes.Checked
        chkJN.Enabled = chkSlopes.Checked AndAlso Not twoWay
        cboPlotCovariate.Enabled = chkFitChart.Checked AndAlso plotColumns.Count > 0
        InvalidateResult()
    End Sub

    Private Sub DestinationChanged(sender As Object, e As Global.System.EventArgs) Handles cboDestination.SelectedIndexChanged
        outputRange.Enabled = cboDestination.SelectedIndex = 0
    End Sub

    Private Sub CommitCheck(sender As Object, e As Global.System.EventArgs) Handles gridCovariates.CurrentCellDirtyStateChanged
        If gridCovariates.IsCurrentCellDirty AndAlso TypeOf gridCovariates.CurrentCell Is DataGridViewCheckBoxCell Then
            gridCovariates.CommitEdit(DataGridViewDataErrorContexts.Commit)
        End If
    End Sub

    Private Sub CovariateChanged(sender As Object, e As DataGridViewCellEventArgs) Handles gridCovariates.CellValueChanged
        If loading Then Return
        If e.ColumnIndex = 0 Then RefreshPlotCovariates()
        InvalidateResult()
    End Sub

    Private Sub RefreshPlotCovariates()
        Dim selectedColumn = If(cboPlotCovariate.SelectedIndex >= 0, plotColumns(cboPlotCovariate.SelectedIndex), -1)
        Dim previousLoading = loading
        loading = True
        Try
            cboPlotCovariate.Items.Clear()
            plotColumns.Clear()
            For Each row As DataGridViewRow In gridCovariates.Rows
                If Not Object.Equals(row.Cells(0).Value, True) Then Continue For
                plotColumns.Add(row.Index)
                cboPlotCovariate.Items.Add(row.Cells(1).Value)
            Next
            If plotColumns.Count > 0 Then cboPlotCovariate.SelectedIndex = Math.Max(0, plotColumns.IndexOf(selectedColumn))
        Finally
            loading = previousLoading
        End Try
        cboPlotCovariate.Enabled = chkFitChart.Checked AndAlso plotColumns.Count > 0
    End Sub

    Private Sub ResetReferences(sender As Object, e As Global.System.EventArgs) Handles btnResetReference.Click
        For Each row As DataGridViewRow In gridCovariates.Rows
            row.Cells(2).Value = ""
        Next
    End Sub

    Private Sub InvalidateResult()
        revision += 1
        request?.Cancel()
        reportSession.Dispose()
        retainedRange = Nothing
        txtSummary.Clear()
        btnCompute.Text = "&Compute"
    End Sub

    Private Function OptionsSnapshot() As AncovaOptions
        gridCovariates.EndEdit()
        Dim selected As New List(Of Integer), references As New List(Of Double?)
        For Each row As DataGridViewRow In gridCovariates.Rows
            If Not Object.Equals(row.Cells(0).Value, True) Then Continue For
            selected.Add(row.Index)
            Dim raw = Convert.ToString(row.Cells(2).Value, CultureInfo.CurrentCulture)
            references.Add(If(String.IsNullOrWhiteSpace(raw), CType(Nothing, Double?), ParseNumber(raw, "covariate reference")))
        Next
        Dim output = AncovaOutput.None
        Dim controls = {chkMarginal, chkSimple, chkCells, chkSlopePairs, chkJN, chkCoefficients,
            chkResiduals, chkMeansChart, chkFitChart, chkResidualChart}
        For i = 0 To controls.Length - 1
            If controls(i).Checked AndAlso controls(i).Enabled Then output = output Or CType(1 << i, AncovaOutput)
        Next
        Dim plotColumn = If(cboPlotCovariate.SelectedIndex >= 0, plotColumns(cboPlotCovariate.SelectedIndex), -1)
        If chkFitChart.Checked AndAlso Not selected.Contains(plotColumn) Then
            Throw New ArgumentException("Choose a selected covariate for the fitted-line chart.")
        End If
        Return New AncovaOptions(cboY.SelectedIndex, cboA.SelectedIndex, selected, cboB.SelectedIndex,
            CType(cboDesign.SelectedIndex, AncovaDesign), chkSlopes.Checked, chkHeadings.Checked, chkSkip.Checked,
            references, cboLabel.SelectedIndex - 1, ParseNumber(txtAlpha.Text, "alpha"),
            CType(cboSS.SelectedIndex + 1, LinearModelSumOfSquares), CType(cboAdjustment.SelectedIndex, AncovaAdjustment),
            output, CultureInfo.CurrentCulture.Name, selected.IndexOf(plotColumn))
    End Function

    Private Shared Function ParseNumber(text As String, label As String) As Double
        Dim number As Double
        If Not Double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, number) OrElse
            Double.IsInfinity(number) OrElse Double.IsNaN(number) Then Throw New ArgumentException("Enter a finite " & label & ".")
        Return number
    End Function

    ' Excel can dispatch a modeless click without a WinForms synchronization context.
    ' Start the whole operation on the form thread so Await, Catch and Finally
    ' also return there. The helper restores Excel's context as soon as we yield.
    Private Sub ValidateClick(sender As Object, e As Global.System.EventArgs) Handles btnValidate.Click
        WindowsCompetingRiskWorkflow.StartOnFormThread(Me, Sub() RunAncova(True))
    End Sub

    Private Sub ComputeClick(sender As Object, e As Global.System.EventArgs) Handles btnCompute.Click
        WindowsCompetingRiskWorkflow.StartOnFormThread(Me, Sub() RunAncova(False))
    End Sub

    Private Async Sub RunAncova(validateOnly As Boolean)
        Await Process(validateOnly)
    End Sub

    Private Async Function Process(validateOnly As Boolean) As Task
        If request IsNot Nothing Then Return
        request = New CancellationTokenSource
        Dim token = request.Token
        btnCompute.Enabled = False
        btnValidate.Enabled = False
        Try
            If Not validateOnly AndAlso reportSession.CanReplay() Then
                Publish()
                Return
            End If
            btnCompute.Text = "&Compute"
            If columnsFor Is Nothing OrElse columnsFor <> inputRange.InputAddress() Then
                Throw New ArgumentException("Load the worksheet columns and choose the model roles.")
            End If
            Dim options = OptionsSnapshot()
            Dim version = revision
            Dim acquired As SpreadsheetRangeData
            Dim inputDisclosure As String
            Dim source As InteropExcel.Range
            Using WindowsWorksheetIo.BeginCommand(InputConsent)
                reportSession.Begin({inputRange}, Function() Not IsDisposed AndAlso Not token.IsCancellationRequested AndAlso revision = version)
                source = inputRange.ResolveInputRange()
                Dim shape = ExcelDnaSharedApplicationAdapter.ToRangeReference(source)
                Dim sheet = DirectCast(source.Worksheet, InteropExcel.Worksheet)
                If shape.StartRow = 1 AndAlso shape.RowCount = sheet.Rows.Count Then
                    Dim rows = Math.Max(1, ExcelDnaDataImporter.LastOccupiedRow(source))
                    source = sheet.Range(ExcelDnaSharedApplicationAdapter.BoundedCoordinateAddress(1, shape.StartColumn, rows, shape.ColumnCount))
                End If
                acquired = ExcelDnaSharedApplicationAdapter.ToRangeData(source, InputSizeLimits.NativeWorksheet, token)
                inputDisclosure = WindowsWorksheetIo.InputDisclosure()
                retainedRange = sheet.Range(acquired.Address)
            End Using
            Dim before = BeforeEvaluation
            Dim result = Await Task.Run(
                Function()
                    before?.Invoke()
                    Return AncovaApplicationService.Evaluate(acquired, options, validateOnly, token)
                End Function, token)
            token.ThrowIfCancellationRequested()
            reportSession.EnsureCurrent()
            If result.Validation.HasErrors Then
                txtSummary.Text = String.Join(Environment.NewLine, AncovaApplicationService.Faults(result.Validation).Select(Function(f) f.Message))
                tabs.SelectedTab = tabInput
                Return
            End If
            txtSummary.Text = If(String.IsNullOrEmpty(inputDisclosure), "", inputDisclosure & Environment.NewLine) & Summarize(result.Output)
            If validateOnly Then
                tabs.SelectedTab = tabInput
                Return
            End If
            Dim drawings As IReadOnlyList(Of NativeWorksheetDrawing) = Nothing
            Dim document = AncovaChartExcel.Prepare(result.Output, drawings)
            reportSession.Complete(document, inputDisclosure, options.Alpha, drawings)
            btnCompute.Text = "&Write results"
            Publish()
        Catch ex As OperationCanceledException
            If Not IsDisposed AndAlso Not token.IsCancellationRequested Then txtSummary.Text = "Operation cancelled."
        Catch ex As Exception When TypeOf ex Is ArgumentException OrElse TypeOf ex Is InvalidOperationException OrElse
            TypeOf ex Is Runtime.InteropServices.COMException
            If Not IsDisposed Then
                txtSummary.Text = ex.Message
                tabs.SelectedTab = tabInput
            End If
        Finally
            request.Dispose()
            request = Nothing
            If Not IsDisposed Then
                btnCompute.Enabled = True
                btnValidate.Enabled = True
            End If
        End Try
    End Function

    Private Sub Publish()
        reportSession.Publish(Me, outputRange, Function() cboDestination.SelectedIndex,
            verify:=Sub() request.Token.ThrowIfCancellationRequested(),
            newWorksheetBook:=inputRange.ExcelWorkBook, sourceRanges:={retainedRange},
            previewConsent:=ExtractConsent, overwriteConsent:=OverwriteConsent,
            reportNotice:=Sub(message)
                              txtSummary.AppendText(Environment.NewLine & message)
                              tabs.SelectedTab = tabInput
                          End Sub)
    End Sub

    Private Shared Function Summarize(output As OutputDocument) As String
        Dim lines As New List(Of String)
        For Each item In output.Artifacts
            Dim diagnostic = TryCast(item, OutputDiagnosticArtifact)
            If diagnostic IsNot Nothing Then lines.Add(diagnostic.Message)
            Dim table = TryCast(item, OutputTableArtifact)
            If table Is Nothing OrElse Not {"table-ancova-model", "table-ancova-reference", "table-ancova-counts",
                "table-ancova-ranges", "table-ancova-feasibility"}.Contains(table.Id) Then Continue For
            Dim cells = table.Model.Values
            For i = 0 To table.RowCount - 1
                Dim row = i
                lines.Add(String.Join("  ", Enumerable.Range(0, table.ColumnCount).
                    Select(Function(col) Convert.ToString(cells(row, col), CultureInfo.CurrentCulture)).Where(Function(s) s.Length > 0)))
            Next
        Next
        Return String.Join(Environment.NewLine, lines)
    End Function

    Private Sub CloseOrCancel(sender As Object, e As Global.System.EventArgs) Handles btnCancel.Click
        If request Is Nothing Then
            Close()
        Else
            request.Cancel()
        End If
    End Sub

    Private Sub Retire(sender As Object, e As Global.System.EventArgs) Handles Me.Disposed
        request?.Cancel()
        reportSession.Dispose()
    End Sub
End Class
