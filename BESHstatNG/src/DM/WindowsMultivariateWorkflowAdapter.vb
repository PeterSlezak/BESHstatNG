Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.Multivariate
Imports System
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.AppInfrastructure

''' <summary>Post-acquisition bridge only. Original importers, controls, culture-aware
''' Excel numeric parsing, Core calculation and native writer lifetime remain Windows-owned.</summary>
Public NotInheritable Class WindowsMultivariateWorkflowAdapter
    Private Sub New()
    End Sub
    Public Shared Function Capture(kind As MultivariateAnalysisKind, data As DataObj,
                                   Optional rowLabels() As String = Nothing, Optional groups() As String = Nothing,
                                   Optional selectedKeys() As String = Nothing) As MultivariateInputIntent
        Return New MultivariateInputIntent(kind, data.nRows, data.nCols, data.varNames, data.RowIds, rowLabels, groups, selectedKeys)
    End Function
    Friend Shared Function PreparePca(data As DataObj, input As MultivariateInputIntent, options As MultivariatePcaOptions,
                                      maximumIterations As Integer, epsilon As Double) As PCA
        Dim model As New PCA
        model.dataInputs(data.DataDbl, input.SourceRowIds, input.VariableNames, options.Label)
        options.Configure(model, maximumIterations, epsilon)
        model.Calculate(options.CoreRetention, options.Value)
        Return model
    End Function

    Friend Shared Function PlanPcaDrawings(report As DeferredWorksheetWorkbook, projection As MultivariateComponentProjection,
                                           model As PCA, Optional groupKeys As String() = Nothing) As String
        Dim keys = If(groupKeys Is Nothing, Nothing, DirectCast(groupKeys.Clone(), String()))
        For Each binding In projection.PlotData
            Dim plot = binding.Request
            If model.PlotComponentCount < plot.MinimumDimensions Then Continue For
            report.AddChart(plot.Kind.ToString(), Sub(book) RenderPcaRequest(plot, projection.Input, model, ChartSheetFactory(book), keys))
        Next

        Dim available = model.StandardizedColumnAvailable
        If available Is Nothing OrElse Not available.Contains(False) Then Return Nothing
        Dim notice = "This covariance PCA used singular value decomposition. The Jacobi settings do not govern this fit."
        If model.PlotComponentCount < 2 Then
            notice &= " The 2D score and loading plots and the biplots require two resolved retained components."
        End If
        If model.PlotComponentCount < 3 Then
            notice &= " The 3D plots require three resolved retained components."
        End If
        Return notice
    End Function

    Friend Shared Sub ImportMca(operation As WindowsImportOperation, data As DataObj, hasHeader As Boolean)
        operation.ImportInto(0, data, 20000, If(hasHeader, 1, 0))
    End Sub

    Friend Shared Function PrepareMca(data As DataObj, hasHeader As Boolean, selectedKeys As String(),
                                       ByRef projection As MultivariateComponentProjection) As CA
        Dim intent = Capture(MultivariateAnalysisKind.MCA, data, selectedKeys:=selectedKeys)
        Dim model As New CA
        model.DataMultiple(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(data.FinalData), intent.VariableNames,
            System.Threading.CancellationToken.None, CorrespondenceApplicationService.MaximumDensePositions, CorrespondenceApplicationService.MaximumBurtPositions)
        model.CalculatePortable(System.Threading.CancellationToken.None)
        projection = MultivariateComponentProjectionPolicy.Mca(New MultivariateMcaTransformIntent(intent, hasHeader),
            model, data.FinalData, usePositionalCategoryOwnership:=True)
        Return model
    End Function

    Friend Shared Sub PlanMcaDrawings(report As DeferredWorksheetWorkbook, projection As MultivariateComponentProjection,
                                      model As CA)
        For Each binding In projection.PlotData
            Dim plot = binding.Request
            If MultivariateChartPresentation.CorrespondencePlotDiagnostic(plot, model, binding) <> String.Empty Then Continue For
            Dim data = binding
            report.AddChart(plot.Kind.ToString(), Sub(book) RenderMcaRequest(plot, model, ChartSheetFactory(book), data))
        Next
    End Sub

    Friend Shared Sub PlanFactorDrawings(report As DeferredWorksheetWorkbook, projection As MultivariateFactorProjection,
                                         model As FactorAnalysis)
        For Each binding In projection.Plots
            Select Case binding.Request.Kind
                Case MultivariatePlotKind.Scree
                    report.AddChart("Scree", Sub(book) graphics.FactorAnalysisPlotExcel.ScreePlotCaptured(model, ChartSheetFactory(book)))
                Case MultivariatePlotKind.Loadings2D
                    report.AddChart("Loadings 2D", Sub(book) graphics.FactorAnalysisPlotExcel.LoadingPlot2DCaptured(model, ChartSheetFactory(book)))
                Case MultivariatePlotKind.Loadings3D
                    report.AddChart("Loadings 3D", Sub(book) graphics.FactorAnalysisPlotExcel.LoadingPlot3DCaptured(model, ChartSheetFactory(book)))
            End Select
        Next
    End Sub

    Private Shared Function ChartSheetFactory(book As Microsoft.Office.Interop.Excel.Workbook) As Func(Of Object)
        Return Function() DirectCast(book.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
    End Function

    Public Shared Sub RenderPca(report As MultivariateReport, model As Global.BESHStatNG.Core.Multivariate.PCA)
        For Each plot In report.Plots
            RenderPcaRequest(plot, report.Input, model)
        Next
    End Sub
    Public Shared Sub RenderPca(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.PCA)
        For Each binding In projection.PlotData
            RenderPcaRequest(binding.Request, projection.Input, model)
        Next
    End Sub
    Friend Shared Sub RenderPcaCaptured(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.PCA,
                                        workbook As Microsoft.Office.Interop.Excel.Workbook)
        If workbook Is Nothing Then Throw New ArgumentNullException(NameOf(workbook))
        Dim create As Func(Of Object) = Function() DirectCast(workbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
        For Each binding In projection.PlotData
            RenderPcaRequest(binding.Request, projection.Input, model, create)
        Next
    End Sub
    Private Shared Sub RenderPcaRequest(plot As MultivariatePlotIntent, input As MultivariateInputIntent, model As Global.BESHStatNG.Core.Multivariate.PCA,
                                        Optional create As Func(Of Object) = Nothing, Optional groupKeys As String() = Nothing)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        If model.PlotComponentCount < plot.MinimumDimensions Then Return
        If create Is Nothing Then create = Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
            Select Case plot.Kind
                Case MultivariatePlotKind.Scree : graphics.PcaPlotExcel.ScreePlotCaptured(model, create)
                Case MultivariatePlotKind.Scores2D : graphics.PcaPlotExcel.ScorePlot2DCaptured(model, create, input.RowLabels, input.GroupLabels, groupKeys)
                Case MultivariatePlotKind.Loadings2D : graphics.PcaPlotExcel.LoadingPlot2DCaptured(model, create)
                Case MultivariatePlotKind.Biplot : graphics.PcaPlotExcel.BiplotCaptured(model, create, plot.Scaling, input.RowLabels, input.GroupLabels, groupKeys)
                Case MultivariatePlotKind.Scores3D : graphics.PcaPlotExcel.ScorePlot3DCaptured(model, create, input.RowLabels, input.GroupLabels, groupKeys)
                Case MultivariatePlotKind.Loadings3D : graphics.PcaPlotExcel.LoadingPlot3DCaptured(model, create)
            End Select
    End Sub
    Public Shared Sub RenderMca(report As MultivariateReport, model As Global.BESHStatNG.Core.Multivariate.CA)
        Dim warnings As New Collections.Generic.List(Of String)
        For Each plot In report.Plots
            Dim warning = RenderMcaRequest(plot, model)
            If warning <> String.Empty Then warnings.Add(warning)
        Next
        ThrowCorrespondenceWarnings(warnings)
    End Sub
    Public Shared Sub RenderMca(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA)
        ThrowCorrespondenceWarnings(RenderCorrespondenceProjection(projection, model, Nothing, Nothing))
    End Sub
    Friend Shared Function RenderMcaCaptured(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA,
                                             workbook As Microsoft.Office.Interop.Excel.Workbook) As Collections.Generic.IReadOnlyList(Of String)
        If workbook Is Nothing Then Throw New ArgumentNullException(NameOf(workbook))
        Dim create As Func(Of Object) = Function() DirectCast(workbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
        Return RenderCorrespondenceProjection(projection, model, create, Nothing)
    End Function
    Friend Shared Function AppendCorrespondenceChartWarnings(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA,
                                                            reports As Collections.Generic.ICollection(Of ResultTable)) As Collections.Generic.IReadOnlyList(Of String)
        If projection Is Nothing Then Throw New ArgumentNullException(NameOf(projection))
        If reports Is Nothing Then Throw New ArgumentNullException(NameOf(reports))
        Dim warnings As New Collections.Generic.List(Of String)
        For Each binding In projection.PlotData
            Dim warning = MultivariateChartPresentation.CorrespondencePlotDiagnostic(binding.Request, model, binding)
            If warning = String.Empty Then Continue For
            warnings.Add(warning)
            Dim table As New ResultTable
            table.AddTitle("Correspondence chart unavailable")
            table.SetBody(New Object(,) {{warning & " Statistical tables and other available charts are retained."}})
            reports.Add(table)
        Next
        Return warnings.AsReadOnly()
    End Function
    Private Shared Function RenderCorrespondenceProjection(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA,
                                                           create As Func(Of Object), worksheet As Microsoft.Office.Interop.Excel.Worksheet) As Collections.Generic.IReadOnlyList(Of String)
        If projection Is Nothing Then Throw New ArgumentNullException(NameOf(projection))
        Dim warnings As New Collections.Generic.List(Of String)
        For Each binding In projection.PlotData
            Dim warning = RenderMcaRequest(binding.Request, model, create, binding, worksheet)
            If warning <> String.Empty Then warnings.Add(warning)
        Next
        Return warnings.AsReadOnly()
    End Function
    Private Shared Sub ThrowCorrespondenceWarnings(warnings As Collections.Generic.IEnumerable(Of String))
        Dim message = String.Join(" ", warnings)
        If message <> String.Empty Then Throw New InvalidOperationException(message)
    End Sub
    Private Shared Function RenderMcaRequest(plot As MultivariatePlotIntent, model As Global.BESHStatNG.Core.Multivariate.CA,
                                             Optional create As Func(Of Object) = Nothing,
                                             Optional binding As MultivariatePlotDataProjection = Nothing,
                                             Optional worksheet As Microsoft.Office.Interop.Excel.Worksheet = Nothing) As String
        Dim warning = MultivariateChartPresentation.CorrespondencePlotDiagnostic(plot, model, binding)
        If warning <> String.Empty Then Return warning
        If create Is Nothing Then create = Function() DirectCast(AppGlobals.app.ActiveWorkbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
        Select Case plot.Kind
            Case MultivariatePlotKind.Correspondence : graphics.CorrespondenceAnalysisPlotExcel.CorrespondencePlotCaptured(model, create, worksheet)
            Case MultivariatePlotKind.Contribution : graphics.CorrespondenceAnalysisPlotExcel.ContributionPlotCaptured(model, plot.Axis, plot.RowContribution, create, worksheet)
        End Select
        Return String.Empty
    End Function
    Private Shared Sub WriteSection(writer As ResultTableWriterBase, section As MultivariateResultSection, payload As Object, tall As Boolean)
        writer.setRowPointer(section.StartRow)
        writer.setColumnPointer(section.StartColumn)
        writer.write(payload, tall)
    End Sub
    Public Shared Sub WritePcaData(writer As ResultTableWriterBase, original(,) As Object, model As Global.BESHStatNG.Core.Multivariate.PCA, projection As MultivariateComponentProjection)
        MultivariateComponentProjectionPolicy.VisitPca(projection, original, model, Sub(section, payload, tall) WriteSection(writer, section, payload, tall))
    End Sub
    Public Shared Sub WriteMcaData(writer As ResultTableWriterBase, original(,) As Object, model As Global.BESHStatNG.Core.Multivariate.CA, projection As MultivariateComponentProjection)
        MultivariateComponentProjectionPolicy.VisitMca(projection, original, model, Sub(section, payload, tall) WriteSection(writer, section, payload, tall))
    End Sub
    Public Shared Function CaptureLabelledCa(data As DataObj, labels() As String) As MultivariateContingencyInput
        Return MultivariateCorrespondenceInputPolicy.Labelled(data.nRows, data.nCols, data.varNames, data.RowIds, labels)
    End Function
    Public Shared Function ConvertLabelledCaCounts(data As DataObj, input As MultivariateContingencyInput) As Integer(,)
        Return ConvertCaCounts(data, input)
    End Function
    Friend Shared Function PrepareCa(data As DataObj, labelled As Boolean, ByRef input As MultivariateContingencyInput,
                                     ByRef counts(,) As Integer) As CA
        If labelled Then
            Dim labels = Global.BESHStatNG.Core.DataManagement.ArrayUtilities.Array2strArray(Global.BESHStatNG.Core.DataManagement.ArrayUtilities.GetColumn(data.FinalData, 0))
            input = CaptureLabelledCa(data, labels)
        Else
            input = MultivariateCorrespondenceInputPolicy.Unlabelled(data.nRows, data.nCols, data.varNames, data.RowIds)
        End If
        counts = ConvertCaCounts(data, input)
        Dim model As New CA
        model.data(counts, input.RowLabels, If(labelled, data.varNames.Skip(1).ToArray(), Nothing))
        model.CalculatePortable(System.Threading.CancellationToken.None)
        Return model
    End Function
    Private Shared Function ConvertCaCounts(data As DataObj, input As MultivariateContingencyInput) As Integer(,)
        If input.CandidateOnly Then Throw New InvalidOperationException("Dormant unlabelled CA mapping cannot activate the Windows conversion path.")
        Dim counts(input.RowCount - 1, input.CountColumnCount - 1) As Integer
        For i = 0 To UBound(data.FinalData, 1)
            For j = input.FirstCountSourceColumn To UBound(data.FinalData, 2)
                counts(i, input.ResultColumn(j)) = CInt(data.FinalData(i, j))
            Next
        Next
        Return counts
    End Function
    Friend Shared Function PlanCorrespondenceDrawings(projection As MultivariateComponentProjection, model As CA,
                                                       chartSheet As Boolean) As Collections.Generic.List(Of NativeWorksheetDrawing)
        Dim drawings As New Collections.Generic.List(Of NativeWorksheetDrawing)
        For Each binding In projection.PlotData
            Dim data = binding
            Dim warning = MultivariateChartPresentation.CorrespondencePlotDiagnostic(data.Request, model, data)
            If warning <> String.Empty Then Continue For
            drawings.Add(NativeWorksheetDrawing.AtAnchor(data.Request.Kind.ToString(), 520, 325,
                Sub(sheet, anchor, notice)
                    Dim book = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
                    If chartSheet Then
                        RenderMcaRequest(data.Request, model, ChartSheetFactory(book), data)
                    Else
                        Dim create As Func(Of Object) =
                            Function()
                                Dim owned = sheet.Shapes.AddChart(Left:=anchor.Left, Top:=anchor.Top, Width:=520, Height:=325)
                                Try
                                    Return DirectCast(owned.Chart, Microsoft.Office.Interop.Excel.Chart)
                                Catch failure As Exception
                                    Try : owned.Delete() : Catch cleanup As Exception : failure.Data("OwnedChartCleanupFailure") = cleanup : End Try
                                    Throw
                                End Try
                            End Function
                        RenderMcaRequest(data.Request, model, create, data)
                    End If
                End Sub))
        Next
        Return drawings
    End Function

    Public Shared Sub RenderCa(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA,
                               Optional ws As Microsoft.Office.Interop.Excel.Worksheet = Nothing)
        ThrowCorrespondenceWarnings(RenderCaAvailable(projection, model, ws))
    End Sub
    Friend Shared Function RenderCaAvailable(projection As MultivariateComponentProjection, model As Global.BESHStatNG.Core.Multivariate.CA,
                                             Optional ws As Microsoft.Office.Interop.Excel.Worksheet = Nothing,
                                             Optional workbook As Microsoft.Office.Interop.Excel.Workbook = Nothing) As Collections.Generic.IReadOnlyList(Of String)
        Dim create As Func(Of Object) = Nothing
        If workbook IsNot Nothing Then create = Function() DirectCast(workbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
        Return RenderCorrespondenceProjection(projection, model, create, ws)
    End Function
    Public Shared Sub WriteClusterData(writer As ResultTableWriterBase, original(,) As Object, request As MultivariateKMeansRequest)
        writer.setRowPointer(request.DataSection.HeaderRow)
        writer.setColumnPointer(request.DataSection.FirstColumn)
        writer.write(request.DataTable(original))
    End Sub
    Public Shared Sub WriteClusterData(writer As ResultTableWriterBase, original(,) As Object, request As MultivariateHierarchicalRequest)
        writer.setRowPointer(request.DataSection.HeaderRow)
        writer.setColumnPointer(request.DataSection.FirstColumn)
        writer.write(request.DataTable(original))
    End Sub
    Public Shared Sub RenderDendrogram(result As Global.BESHStatNG.Core.Multivariate.HierarchicalClusterResult, ws As Microsoft.Office.Interop.Excel.Worksheet, request As MultivariateDendrogramRequest)
        graphics.ClusterAnalysisPlotExcel.CreateDendrogramChart(result, ws:=ws,
            topLeftCellAddress:=request.Anchor, chartWidth:=request.Width, chartHeight:=request.Height,
            heightMode:=request.HeightMode, orientation:=request.Orientation, labelMode:=request.LabelMode,
            chartTitle:=request.Title, cutMode:=request.Cut.Mode,
            membershipClusterCount:=request.Cut.Clusters, membershipCutHeight:=request.Cut.Height)
    End Sub
    Public Shared Sub WriteFactorData(writer As ResultTableWriterBase, original(,) As Object, projection As MultivariateFactorProjection)
        writer.setRowPointer(projection.Request.DataSection.HeaderRow)
        writer.setColumnPointer(projection.Request.DataSection.FirstColumn)
        writer.write(projection.Request.DataTable(original))
    End Sub
    Public Shared Sub WriteDiscriminantData(writer As ResultTableWriterBase, original(,) As Object, groups() As Object, projection As MultivariateDiscriminantProjection)
        writer.setRowPointer(projection.Request.DataSection.HeaderRow)
        writer.setColumnPointer(projection.Request.DataSection.FirstColumn)
        writer.write(projection.Request.DataTable(original, groups))
    End Sub
    Public Shared Sub RenderFactorProjection(projection As MultivariateFactorProjection, model As Global.BESHStatNG.Core.Multivariate.FactorAnalysis)
        For Each binding In projection.Plots
            Select Case binding.Request.Kind
                Case MultivariatePlotKind.Scree : graphics.FactorAnalysisPlotExcel.ScreePlot(model)
                Case MultivariatePlotKind.Loadings2D : graphics.FactorAnalysisPlotExcel.LoadingPlot2D(model)
                Case MultivariatePlotKind.Loadings3D : graphics.FactorAnalysisPlotExcel.LoadingPlot3D(model)
            End Select
        Next
    End Sub
    Friend Shared Sub RenderFactorProjectionCaptured(projection As MultivariateFactorProjection, model As Global.BESHStatNG.Core.Multivariate.FactorAnalysis,
                                                     workbook As Microsoft.Office.Interop.Excel.Workbook)
        If workbook Is Nothing Then Throw New ArgumentNullException(NameOf(workbook))
        Dim create As Func(Of Object) = Function() DirectCast(workbook.Charts.Add(), Microsoft.Office.Interop.Excel.Chart)
        For Each binding In projection.Plots
            Select Case binding.Request.Kind
                Case MultivariatePlotKind.Scree : graphics.FactorAnalysisPlotExcel.ScreePlotCaptured(model, create)
                Case MultivariatePlotKind.Loadings2D : graphics.FactorAnalysisPlotExcel.LoadingPlot2DCaptured(model, create)
                Case MultivariatePlotKind.Loadings3D : graphics.FactorAnalysisPlotExcel.LoadingPlot3DCaptured(model, create)
            End Select
        Next
    End Sub
    Public Shared Sub RenderFactor(report As MultivariateReport, model As Global.BESHStatNG.Core.Multivariate.FactorAnalysis)
        For Each plot In report.Plots
            Select Case plot.Kind
                Case MultivariatePlotKind.Scree : graphics.FactorAnalysisPlotExcel.ScreePlot(model)
                Case MultivariatePlotKind.Loadings2D : graphics.FactorAnalysisPlotExcel.LoadingPlot2D(model)
                Case MultivariatePlotKind.Loadings3D : graphics.FactorAnalysisPlotExcel.LoadingPlot3D(model)
            End Select
        Next
    End Sub
End Class
