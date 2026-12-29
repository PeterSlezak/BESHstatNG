Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure
Imports Microsoft.Office.Interop.Excel

Public Class Ui11PCA

    Private ReadOnly fittedWorkbook As New WorksheetReportSession()

    Private Sub RetireWorkbookReport(sender As Object, args As Global.System.EventArgs) Handles Me.Disposed
        fittedWorkbook.Dispose()
    End Sub

    Private pWorksheet As Worksheet
    Private pWorkbook As Workbook
    Private VariableColumnsInfo As Dictionary(Of String, VarColumnInfo) 'information of variable/column names inported into the input listbox
    Private AllColumnsInfo As Dictionary(Of String, VarColumnInfo) 'all available columns, including non-numeric, for optional row labels

    Sub New(analysis As String, tagn As Integer, ws As Worksheet)
        ' This call is required by the designer.
        InitializeComponent()
        pWorksheet = ws
        pWorkbook = ws.Parent
        Me.tbEps.Text = FormatUiDouble(0.000001)

        ' Add any initialization after the InitializeComponent() call.
        Me.Text = analysis
        Me.Tag = tagn
        Me.TabPageOptionsPCA.Parent = Nothing
        Me.TabPageOptionsSPM.Parent = Nothing
        Me.TabPageOptionsKmeans.Parent = Nothing
        Me.TabPageOptionsHierarchicalClustering.Parent = Nothing
        Me.TabPageOptionsFA.Parent = Nothing
        Me.TabPageOptionsDA.Parent = Nothing

        If Me.Tag = HelpTopic.ScatterPlotMatrix Then
            Me.TabPageOptionsSPM.Parent = Me.TabControl1

        ElseIf Me.Tag = HelpTopic.PrincipalComponentAnalysis Then
            Me.TabPageOptionsPCA.Parent = Me.TabControl1
            Me.lblGruppingVar.Visible = True
            Me.cbGruppingVar.Visible = True
            Me.lblRowLabel.Visible = True
            Me.cbRowLabel.Visible = True

        ElseIf Me.Tag = HelpTopic.MultipleCorrespondenceAnalysis Then
            Me.ckFirstRow.Visible = True

        ElseIf Me.Tag = HelpTopic.KMeansClustering Then
            Me.TabPageOptionsKmeans.Parent = Me.TabControl1
            Me.cbKmeansInitialization.Items.AddRange(New Object() {"K-Means++", "Forgy", "Random Partition", "User-Specified Centers"})
            Me.cbKmeansDistance.Items.AddRange(New Object() {"Squared Euclidean", "Euclidean"})
            Me.cbKmeansStandardization.Items.AddRange(New Object() {"None", "Z-scores", "Range 0 to 1"})
            Me.cbKmeansMissingPolicy.Items.AddRange(New Object() {"Error on missing", "Listwise deletion"})
            Me.cbKmeansEmptyCluster.Items.AddRange(New Object() {"Farthest observation", "Random observation", "Keep previous center"})
            Me.tbKmeansTolerance.Text = FormatUiDouble(0.000001)
            Me.tbKmeansSeed.Text = AppGlobals.GetDefaultRandomSeedText()
            Me.lblRowLabel.Visible = True
            Me.cbRowLabel.Visible = True

            Me.cbKmeansInitialization.SelectedIndex = 0
            Me.cbKmeansDistance.SelectedIndex = 0
            Me.cbKmeansStandardization.SelectedIndex = 0
            Me.cbKmeansMissingPolicy.SelectedIndex = 0
            Me.cbKmeansEmptyCluster.SelectedIndex = 0
            Me.refKmeansCenters.ExcelConnector = AppGlobals.app
            AddHandler Me.cbKmeansInitialization.SelectedIndexChanged, AddressOf Me.KMeansInitializationChanged
            Me.KMeansInitializationChanged(Me.cbKmeansInitialization, System.EventArgs.Empty)

        ElseIf Me.Tag = HelpTopic.HierarchicalClustering Then
            Me.TabPageOptionsHierarchicalClustering.Parent = Me.TabControl1
            Me.lblRowLabel.Visible = True
            Me.cbRowLabel.Visible = True
            Me.cbHierarchicalLinkage.Items.AddRange(New Object() {"Ward", "Complete", "Average", "Weighted Average", "Single Linkage", "Centroid", "Median"})
            Me.cbHierarchicalDistance.Items.AddRange(New Object() {"Squared Euclidean", "Euclidean", "Manhattan", "Chebyshev", "Minkowski", "Cosine", "Correlation"})
            Me.cbHierarchicalStandardization.Items.AddRange(New Object() {"None", "Z-scores", "Range 0 to 1"})
            Me.cbHierarchicalMissingPolicy.Items.AddRange(New Object() {"Error on missing", "Listwise deletion"})
            Me.cbHierarchicalHeightMode.Items.AddRange(New Object() {"Merge Distance", "Step Levels"})
            Me.cbHierarchicalOrientation.Items.AddRange(New Object() {"Top", "Bottom", "Left", "Right"})
            Me.cbHierarchicalLabelMode.Items.AddRange(New Object() {"Data Labels", "Axis Title", "None"})
            Me.tbHierarchicalMinkowskiPower.Text = FormatUiDouble(2.0)
            Me.tbHierarchicalCutHeight.Text = FormatUiDouble(0.0)
            Me.cbHierarchicalLinkage.SelectedIndex = 0
            Me.cbHierarchicalDistance.SelectedIndex = 0
            Me.cbHierarchicalStandardization.SelectedIndex = 0
            Me.cbHierarchicalMissingPolicy.SelectedIndex = 0
            Me.cbHierarchicalHeightMode.SelectedIndex = 0
            Me.cbHierarchicalOrientation.SelectedIndex = 0
            Me.cbHierarchicalLabelMode.SelectedIndex = 0

            AddHandler Me.cbHierarchicalDistance.SelectedIndexChanged, AddressOf Me.HierarchicalDistanceChanged
            AddHandler Me.optHierarchicalCutByClusters.CheckedChanged, AddressOf Me.HierarchicalMembershipModeChanged
            AddHandler Me.optHierarchicalCutByHeight.CheckedChanged, AddressOf Me.HierarchicalMembershipModeChanged
            Me.HierarchicalDistanceChanged(Me.cbHierarchicalDistance, System.EventArgs.Empty)
            Me.HierarchicalMembershipModeChanged(Me.optHierarchicalCutByClusters, System.EventArgs.Empty)

        ElseIf Me.Tag = HelpTopic.FactorAnalysis Then
            Me.TabPageOptionsFA.Parent = Me.TabControl1
            Me.cbFAExtraction.Items.AddRange(New Object() {"Principal Components", "Principal Axis", "Maximum Likelihood", "Generalized Least Squares", "Image Factoring", "Alpha Factoring"})
            Me.cbFACommunalityInit.Items.AddRange(New Object() {"Squared multiple correlations", "One / full diagonal"})
            Me.cbFAMissingPolicy.Items.AddRange(New Object() {"Error on missing", "Listwise deletion"})
            Me.cbFARotation.Items.AddRange(New Object() {"None", "Varimax", "Quartimax", "Equamax", "Promax"})
            Me.cbFAScoreMethod.Items.AddRange(New Object() {"None", "Regression", "Bartlett"})
            Me.cbFAExtraction.SelectedIndex = 1                ' Principal Axis
            Me.cbFACommunalityInit.SelectedIndex = 0           ' SMC
            Me.cbFAMissingPolicy.SelectedIndex = 0             ' Error on missing
            Me.cbFARotation.SelectedIndex = 1                  ' Varimax
            Me.cbFAScoreMethod.SelectedIndex = 1               ' Regression
            Me.tbFAEps.Text = FormatUiDouble(0.000001)
            AddHandler Me.cbFAExtraction.SelectedIndexChanged, AddressOf Me.FactorAnalysisExtractionChanged
            AddHandler Me.cbFARotation.SelectedIndexChanged, AddressOf Me.FactorAnalysisRotationChanged
            AddHandler Me.optFAExtractFixed.CheckedChanged, AddressOf Me.FactorAnalysisRetentionChanged
            AddHandler Me.optFAExtractEigen.CheckedChanged, AddressOf Me.FactorAnalysisRetentionChanged
            AddHandler Me.optFAExtractVariance.CheckedChanged, AddressOf Me.FactorAnalysisRetentionChanged
            Me.FactorAnalysisExtractionChanged(Me.cbFAExtraction, System.EventArgs.Empty)
            Me.FactorAnalysisRotationChanged(Me.cbFARotation, System.EventArgs.Empty)
            Me.FactorAnalysisRetentionChanged(Me.optFAExtractFixed, System.EventArgs.Empty)

        ElseIf Me.Tag = HelpTopic.DiscriminantAnalysis Then
            Me.TabPageOptionsDA.Parent = Me.TabControl1
            Me.lblGruppingVar.Visible = True
            Me.cbGruppingVar.Visible = True
            Me.lblRowLabel.Visible = True
            Me.cbRowLabel.Visible = True
            Me.cbDAMethod.Items.AddRange(New Object() {"Linear discriminant analysis", "Quadratic discriminant analysis"})
            Me.cbDAStandardization.Items.AddRange(New Object() {"None", "Z-scores", "Range 0 to 1"})
            Me.cbDAMissingPolicy.Items.AddRange(New Object() {"Error on missing", "Listwise deletion"})
            Me.cbDAPriors.Items.AddRange(New Object() {"Proportional to group sizes", "Equal", "User-specified"})
            Me.cbDAValidation.Items.AddRange(New Object() {"None", "Leave-one-out", "K-fold", "Holdout"})
            Me.cbDAMethod.SelectedIndex = 0
            Me.cbDAStandardization.SelectedIndex = 0
            Me.cbDAMissingPolicy.SelectedIndex = 0
            Me.cbDAPriors.SelectedIndex = 0
            Me.cbDAValidation.SelectedIndex = 0
            Me.tbDARegularization.Text = FormatUiDouble(0.00000001)
            Me.tbDASeed.Text = AppGlobals.GetDefaultRandomSeedText()
            Me.tbDAHoldoutFraction.Value = FormatUiDouble(0.3)
            Me.tbDAUserPriors.Enabled = False
            AddHandler Me.cbDAPriors.SelectedIndexChanged, AddressOf Me.DiscriminantPriorModeChanged
            AddHandler Me.cbDAValidation.SelectedIndexChanged, AddressOf Me.DiscriminantValidationChanged
            Me.UpdateDiscriminantOptionStates()
            Me.ckFirstRow.Visible = True

        End If

        Me.WireHelp(Me.btnHelp)
        Me.Populate()
    End Sub

    Private Sub btCalculate_Click(sender As Object, e As System.EventArgs) Handles btCalculate.Click
        Using WindowsWorksheetIo.BeginCommand()
            ExecuteWorksheetAnalysis(sender, e)
        End Using
    End Sub

    Private Sub ExecuteWorksheetAnalysis(sender As Object, e As System.EventArgs)
        Dim inputs As MultivariateInputRun = Nothing
        Try
            If fittedWorkbook.CanReplay() Then
                fittedWorkbook.PublishWorkbook(Me)
                Return
            End If
            Dim centerSheet As Global.Microsoft.Office.Interop.Excel.Worksheet = Nothing
            If Me.Tag = HelpTopic.KMeansClustering AndAlso GetSelectedKMeansInitialization() = KMeansInitializationMethod.UserSpecifiedCenters AndAlso
                Me.refKmeansCenters.ExcelWorkBook IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(Me.refKmeansCenters.InputAddress()) Then
                centerSheet = WorksheetFromRefAdress(Me.refKmeansCenters.InputAddress(), Me.refKmeansCenters.ExcelWorkBook)
            End If
            fittedWorkbook.BeginWorkbook(Me, TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet),
                relatedSources:=If(centerSheet Is Nothing, Nothing, {centerSheet}),
                selectedSheet:=Function() TryCast(pWorksheet, Global.Microsoft.Office.Interop.Excel.Worksheet))
            If Me.Tag = HelpTopic.DiscriminantAnalysis Then
                inputs = GetDiscriminantData()
                Me.RunDiscriminantAnalysis(inputs)
                Return
            End If

            Dim MyData As DataObj = GetData(inputs)
            If MyData.bZeroValid Then 'check for zero valid data
                MsgBox("No valid observations")
                Exit Sub
            End If

            If Me.Tag = HelpTopic.ScatterPlotMatrix Then
                Me.RunSPM(MyData, inputs)
            ElseIf Me.Tag = HelpTopic.PrincipalComponentAnalysis Then
                Me.RunPCA(MyData, inputs)
            ElseIf Me.Tag = HelpTopic.MultipleCorrespondenceAnalysis Then
                Me.RunMCA(MyData, inputs)
            ElseIf Me.Tag = HelpTopic.KMeansClustering Then
                Me.RunKmeans(MyData, inputs)
            ElseIf Me.Tag = HelpTopic.HierarchicalClustering Then
                Me.RunHierarchicalClustering(MyData, inputs)
            ElseIf Me.Tag = HelpTopic.FactorAnalysis Then
                Me.RunFA(MyData, inputs)
            End If
        Catch ex As SpreadsheetInputValidationException When Me.Tag = HelpTopic.DiscriminantAnalysis
            fittedWorkbook.Dispose()
            System.Windows.Forms.MessageBox.Show(Me, WindowsDiscriminantWorkflowAdapter.DescribeIssue(ex.Report.Issues(0)),
                "Check discriminant inputs", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning)
        Catch ex As OperationCanceledException When Me.Tag = HelpTopic.DiscriminantAnalysis
            fittedWorkbook.Dispose()
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True)
        Finally
            inputs = Nothing
        End Try
    End Sub

    Private Sub RunDiscriminantAnalysis(inputs As MultivariateInputRun)
        Dim options As New MultivariateDiscriminantOptions With {
            .Method = Me.GetSelectedDiscriminantMethod(), .Standardization = Me.GetSelectedDiscriminantStandardization(),
            .Missing = Me.GetSelectedDiscriminantMissingPolicy(), .Priors = Me.GetSelectedDiscriminantPriorMode(),
            .Regularization = Me.GetSelectedDiscriminantRegularization(), .Validation = Me.GetSelectedDiscriminantValidationMode()}
        Select Case options.Validation
            Case DiscriminantValidationMode.KFold
                options.Folds = WindowsDiscriminantWorkflowAdapter.ActiveFoldCount(Me.nudDAFolds.Value)
            Case DiscriminantValidationMode.Holdout
                options.HoldoutFraction = CDbl(Me.tbDAHoldoutFraction.Value)
        End Select
        If options.Validation = DiscriminantValidationMode.KFold OrElse options.Validation = DiscriminantValidationMode.Holdout Then
            options.Seed = Me.GetSelectedDiscriminantRandomSeed()
            options.Stratified = Me.ckDAStratified.Checked
        End If
        Dim selected As New DiscriminantInputAnalysisOptions With {
            .Header = If(Me.ckFirstRow.Checked, SpreadsheetHeaderMode.Required, SpreadsheetHeaderMode.None),
            .GroupingColumnIndex = 0, .Model = options}
        WindowsDiscriminantWorkflowAdapter.Run(inputs.Main, selected, Me.tbDAUserPriors.Text,
            pWorkbook.Name, WindowsWorksheetIo.Identity(pWorkbook), WindowsWorksheetIo.Identity(pWorksheet),
            Function(rowIds) Me.GetSelectedDiscriminantRowLabels(rowIds, inputs),
            Sub(fitDA, projection, original, groupLabels)
                Dim request = projection.Request
                Dim workbookReport As New DeferredWorksheetWorkbook
                Dim wrData = workbookReport.Add(request.DataSection.SheetName)
                WindowsMultivariateWorkflowAdapter.WriteDiscriminantData(wrData, original, groupLabels, projection)
                Dim wrSummary = workbookReport.Add(request.ResultsSheetName)
                Dim report = projection.ProjectReport(fitDA.wrapResults())
                Dim rr = New ProcessListofResultTables(report.LegacyTables())
                rr.writeToSheet(wrSummary, True)
                fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, inputs.Main.InputWarning)
                fittedWorkbook.PublishWorkbook(Me)
            End Sub)
    End Sub

    Private Sub RunFA(MyData As DataObj, inputs As MultivariateInputRun)
        Dim intent = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.Factor, MyData, selectedKeys:=Me.lbXs.Items.Cast(Of Object)().Select(Function(v) CStr(v)).ToArray())
        Dim fitFA As New Global.BESHStatNG.Core.Multivariate.FactorAnalysis
        fitFA.dataInputs(MyData.DataDbl, MyData.RowIds, MyData.varNames)
        Dim options As New MultivariateFactorOptions With {
            .MaximumIterations = CInt(Me.nudFAMaxIter.Value), .Epsilon = ParseUiDouble(Me.tbFAEps.Text, "Convergence tolerance"),
            .MatrixType = Me.GetSelectedFAMatrixType(), .Extraction = Me.GetSelectedFAExtractionMethod(),
            .Retention = Me.GetSelectedFARetentionMethod(), .RetentionValue = Me.GetSelectedFARetentionValue(),
            .Rotation = Me.GetSelectedFARotationMethod(), .Scores = Me.GetSelectedFAScoreMethod(),
            .Communality = Me.GetSelectedFACommunalityInitialization(), .Missing = Me.GetSelectedFAMissingPolicy(),
            .KaiserNormalization = Me.ckFAKaiserNormalization.Checked, .PromaxPower = CDbl(Me.nudFAPromaxPower.Value)}
        Dim validation = FactorInputApplicationService.ValidateModelOptions(options)
        If validation.HasErrors Then Throw New SpreadsheetInputValidationException(validation)
        Dim request As New MultivariateFactorRequest(intent, options)
        request.Configure(fitFA)
        fitFA.Calculate()
        Dim projection = MultivariateFactorProjectionPolicy.Project(request, fitFA)

        Dim workbookReport As New DeferredWorksheetWorkbook
        Dim wrData = workbookReport.Add(request.DataSection.SheetName)
        WindowsMultivariateWorkflowAdapter.WriteFactorData(wrData, MyData.FinalData, projection)

        Dim wrSummary = workbookReport.Add(request.ResultsSheetName)
        Dim report = projection.ProjectReport(fitFA.wrapResults())
        Dim rr = New ProcessListofResultTables(report.LegacyTables())
        rr.writeToSheet(wrSummary, True)

        WindowsMultivariateWorkflowAdapter.PlanFactorDrawings(workbookReport, projection, fitFA)
        Dim notices = {inputs.Main.InputWarning}.Concat(fitFA.Factorability.Notices.Select(Function(item) item.Value))
        If Not String.IsNullOrEmpty(fitFA.ScoreAvailabilityReason) Then
            notices = notices.Append(fitFA.ScoreAvailabilityReason)
        End If
        If Not Object.ReferenceEquals(fitFA.ImpliedCommonCovariance, fitFA.CommonVarianceMatrix) Then
            notices = notices.Append("One or more reported communalities were bounded by the working variance.")
        End If
        Dim disclosure = String.Join(Environment.NewLine, notices.Where(Function(line) Not String.IsNullOrWhiteSpace(line)))
        fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, disclosure)
        fittedWorkbook.PublishWorkbook(Me)
    End Sub

    Private Sub RunHierarchicalClustering(MyData As DataObj, inputs As MultivariateInputRun)
        Dim rowLabels() As String = Me.GetSelectedKMeansRowLabels(MyData, inputs)

        Dim intent = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.Hierarchical, MyData, rowLabels, selectedKeys:=Me.lbXs.Items.Cast(Of Object)().Select(Function(v) CStr(v)).ToArray())
        Dim fitHierarchical As New Global.BESHStatNG.Core.Multivariate.HierarchicalClustering
        fitHierarchical.dataInputs(MyData.DataDbl, rowLabels, MyData.varNames)
        Dim options As New MultivariateHierarchicalOptions With {
            .Linkage = Me.GetSelectedHierarchicalLinkage(), .Distance = Me.GetSelectedHierarchicalDistanceMetric(),
            .MinkowskiPower = ParseUiDouble(Me.tbHierarchicalMinkowskiPower.Text, "Minkowski power"),
            .Standardization = Me.GetSelectedHierarchicalStandardization(), .Missing = Me.GetSelectedHierarchicalMissingPolicy()}
        Dim request As New MultivariateHierarchicalRequest(intent, options)
        request.Configure(fitHierarchical)
        options.Cut = Me.GetSelectedHierarchicalMembershipMode()
        options.Clusters = CInt(Me.nudHierarchicalClusters.Value)
        options.CutHeight = ParseUiDouble(Me.tbHierarchicalCutHeight.Text, "Cut height")
        Dim cut As New MultivariateClusterCutRequest(options.Cut, options.Clusters, options.CutHeight)
        cut.Configure(fitHierarchical)
        Try
            fitHierarchical.Fit()
        Catch ex As Global.BESHStatNG.Core.Multivariate.UndefinedClusteringProfileException
            Dim diagnostic = request.DescribeUndefinedProfiles(ex).Replace(vbLf, vbLf & "Affected worksheet rows (total followed by row numbers) " & vbLf)
            System.Windows.Forms.MessageBox.Show(Me, diagnostic, "Hierarchical clustering", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning)
            Return
        End Try

        Dim workbookReport As New DeferredWorksheetWorkbook
        Dim wrData = workbookReport.Add("Data")
        WindowsMultivariateWorkflowAdapter.WriteClusterData(wrData, MyData.FinalData, request)

        Dim projection = MultivariateClusteringProjectionPolicy.Hierarchical(request, cut, fitHierarchical.Result, fitHierarchical.wrapResults())
        Dim res = projection.LegacyTables()
        Dim wrSummary = workbookReport.Add(projection.ResultsSheetName)
        Dim rr = New ProcessListofResultTables(res)
        rr.writeToSheet(wrSummary, True)

        Dim plotPlan = MultivariateReportPolicy.PlotPlan(intent.Kind,
            Me.grpHierarchicalDendrogram IsNot Nothing AndAlso Me.ckHierarchicalCreateDendrogram.Checked)
        If plotPlan.Count > 0 Then
            Dim dendrogram As New MultivariateDendrogramRequest(
                Me.GetSelectedHierarchicalDendrogramHeightMode(), Me.GetSelectedHierarchicalDendrogramOrientation(),
                Me.GetSelectedHierarchicalDendrogramLabelMode(), New MultivariateClusterCutRequest(
                    Me.GetSelectedHierarchicalMembershipMode(), CInt(Me.nudHierarchicalClusters.Value),
                    ParseUiDouble(Me.tbHierarchicalCutHeight.Text, "Cut height")))
            workbookReport.Add("Dendrogram").Drawings.Add(New NativeWorksheetDrawing("Dendrogram",
                Sub(sheet, area, notice) WindowsMultivariateWorkflowAdapter.RenderDendrogram(fitHierarchical.Result, sheet, dendrogram),
                rows:=CInt(Math.Ceiling(dendrogram.Height / 12)), columns:=CInt(Math.Ceiling(dendrogram.Width / 42)),
                fixedPosition:=New System.Drawing.Rectangle(0, 0, CInt(dendrogram.Width), CInt(dendrogram.Height))))
        End If
        fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, inputs.Main.InputWarning)
        fittedWorkbook.PublishWorkbook(Me)
    End Sub

    Private Sub RunKmeans(MyData As DataObj, inputs As MultivariateInputRun)
        Dim rowLabels() As String = Me.GetSelectedKMeansRowLabels(MyData, inputs)

        Dim intent = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.KMeans, MyData, rowLabels, selectedKeys:=Me.lbXs.Items.Cast(Of Object)().Select(Function(v) CStr(v)).ToArray())
        Dim fitKmeans As New Global.BESHStatNG.Core.Multivariate.KMeans
        fitKmeans.dataInputs(MyData.DataDbl, rowLabels, MyData.varNames)

        Dim initialization As Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod = Me.GetSelectedKMeansInitialization()
        Dim centersIntent As MultivariateStartingCentersIntent = Nothing
        If initialization = Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.UserSpecifiedCenters Then
            Dim centers = ImportKMeansStartingCenters(expectedClusters:=CInt(Me.nudKmeansClusters.Value),
                                                         expectedVariables:=MyData.nCols, operation:=inputs.Centers)
            fitKmeans.startingCentersInputs(centers)
            centersIntent = New MultivariateStartingCentersIntent(centers.GetLength(0), centers.GetLength(1))
        End If

        Dim seed As Integer = MultivariateWorkflowPolicy.Seed(Nothing)
        If Me.tbKmeansSeed IsNot Nothing AndAlso Me.tbKmeansSeed.Text.Trim() <> String.Empty Then
            seed = ParseUiInteger(Me.tbKmeansSeed.Text, "Random seed")
        End If

        Dim options As New MultivariateKMeansOptions With {
            .Clusters = CInt(Me.nudKmeansClusters.Value), .Initialization = initialization,
            .Distance = Me.GetSelectedKMeansDistanceMetric(), .Starts = CInt(Me.nudKmeansStarts.Value),
            .MaximumIterations = CInt(Me.nudKmeansMaxIterations.Value),
            .Tolerance = ParseUiDouble(Me.tbKmeansTolerance.Text, "Convergence tolerance"),
            .Standardization = Me.GetSelectedKMeansStandardization(), .Missing = Me.GetSelectedKMeansMissingPolicy(),
            .EmptyCluster = Me.GetSelectedKMeansEmptyClusterHandling(), .Seed = seed}
        Dim request As New MultivariateKMeansRequest(intent, options, centersIntent)
        request.Configure(fitKmeans)
        fitKmeans.Fit()

        Dim workbookReport As New DeferredWorksheetWorkbook
        Dim wrData = workbookReport.Add("Data")
        WindowsMultivariateWorkflowAdapter.WriteClusterData(wrData, MyData.FinalData, request)

        Dim projection = MultivariateClusteringProjectionPolicy.KMeans(request, fitKmeans.Result, fitKmeans.wrapResults())
        Dim res = projection.LegacyTables()
        Dim wrSummary = workbookReport.Add(projection.ResultsSheetName)
        Dim rr = New ProcessListofResultTables(res)
        rr.writeToSheet(wrSummary, True)
        fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, inputs.Main.InputWarning)
        fittedWorkbook.PublishWorkbook(Me)
    End Sub

    Private Sub RunMCA(MyData As DataObj, inputs As MultivariateInputRun)
        Dim projection As MultivariateComponentProjection = Nothing
        Dim keys = Me.lbXs.Items.Cast(Of Object)().Select(Function(value) CStr(value)).ToArray()
        Dim mca = WindowsMultivariateWorkflowAdapter.PrepareMca(MyData, Me.ckFirstRow.Checked, keys, projection)

        Dim workbookReport As New DeferredWorksheetWorkbook
        Dim dataSheet = workbookReport.Add("Data")
        WindowsMultivariateWorkflowAdapter.WriteMcaData(dataSheet, MyData.FinalData, mca, projection)

        'MCA numerical results
        Dim report = projection.ToReport(CorrespondenceReport.CoreResultTables(mca, "N/A"))
        Dim res = report.LegacyTables()
        WindowsMultivariateWorkflowAdapter.AppendCorrespondenceChartWarnings(projection, mca, res)
        Dim results = workbookReport.Add("MCA results", beforeSheet:="Data")
        Dim rr = New ProcessListofResultTables(res)
        rr.writeToSheet(results, True)

        'Add figures
        WindowsMultivariateWorkflowAdapter.PlanMcaDrawings(workbookReport, projection, mca)
        fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, inputs.Main.InputWarning)
        fittedWorkbook.PublishWorkbook(Me)
    End Sub

    Private Sub RunPCA(MyData As DataObj, inputs As MultivariateInputRun)
        Dim correlation As Boolean = Me.optCorr.Checked
        Dim rowLabels() As String = Me.GetSelectedPcaRowLabels(MyData, inputs)
        Dim grouping = Me.GetSelectedPcaGroups(MyData, inputs)
        Dim options As New MultivariatePcaOptions(correlation, Me.optExtractEigen.Checked, Me.optExtractFixed.Checked, Me.optExtractVariance.Checked,
            Me.spinBtnExtractEigen.Value, Me.spinBtnExtractComp.Value, Me.spinBtnExtractVariance.Value)
        Dim intent = WindowsMultivariateWorkflowAdapter.Capture(MultivariateAnalysisKind.PCA, MyData, rowLabels, grouping.Labels, selectedKeys:=Me.lbXs.Items.Cast(Of Object)().Select(Function(v) CStr(v)).ToArray())

        Dim objPCA = WindowsMultivariateWorkflowAdapter.PreparePca(MyData, intent, options,
            ParseUiInteger(Me.tbMaxIter.Text, "Maximum iterations"), ParseUiDouble(Me.tbEps.Text, "Convergence epsilon"))

        Dim workbookReport As New DeferredWorksheetWorkbook
        Dim dataSheet = workbookReport.Add("Data")
        Dim projection = MultivariateComponentProjectionPolicy.Pca(intent, objPCA, options, MyData.FinalData)
        WindowsMultivariateWorkflowAdapter.WritePcaData(dataSheet, MyData.FinalData, objPCA, projection)

        'PCA numerical results
        Dim report = projection.ToReport(objPCA.wrapResults())
        Dim res = report.LegacyTables()
        Dim results = workbookReport.Add("PCA results", beforeSheet:="Data")
        Dim rr = New ProcessListofResultTables(res)
        rr.writeToSheet(results, True)

        'Figures
        Dim chartNotice = WindowsMultivariateWorkflowAdapter.PlanPcaDrawings(workbookReport, projection, objPCA, grouping.Keys)
        Dim disclosure = inputs.Main.InputWarning
        If chartNotice IsNot Nothing Then
            disclosure = If(String.IsNullOrEmpty(disclosure), chartNotice, disclosure & Environment.NewLine & chartNotice)
        End If
        fittedWorkbook.CompleteWorkbook(workbookReport, AddressOf inputs.Verify, disclosure)
        fittedWorkbook.PublishWorkbook(Me)
    End Sub

    Private Sub RunSPM(MyData As DataObj, inputs As MultivariateInputRun)
        inputs.Verify()
        Dim spm = New graphics.ScatterPlotMatrix(MyData.DataDbl, MyData.varNames, pWorkbook)
        spm.settingInputs(Me.ckDisplayCorrelCoef.Checked, Me.ckShowRegressionLines.Checked)
        StatisticalOutputSession.PublishChartSheet(Me, pWorkbook, AddressOf inputs.Verify, "scatter plot matrix",
            Function()
                Dim created As Chart = Nothing
                spm.ComputeCaptured(Nothing, Function()
                    created = DirectCast(pWorkbook.Charts.Add(), Chart)
                    Return created
                End Function)
                Return created
            End Function, inputs.Main.InputWarning)
    End Sub

    Private Sub btAddX_Click(sender As Object, e As System.EventArgs) Handles btAddX.Click
        If Me.Tag = HelpTopic.DiscriminantAnalysis Then
            Dim groupingKey As String = Me.GetSelectedDiscriminantGroupingKey()
            If groupingKey <> String.Empty Then
                For Each selectedItem As Object In Me.lbAllColumns.SelectedItems
                    If CStr(selectedItem) = groupingKey Then
                        MsgBox("The grouping variable cannot also be added to the analysis-variable list.", vbExclamation, "Input Error!")
                        Exit Sub
                    End If
                Next
            End If
        End If

        AddItemsToListbox(Me.lbXs, Me.lbAllColumns)
    End Sub

    Private Sub btRemoveX_Click(sender As Object, e As System.EventArgs) Handles btRemoveX.Click
        Remove_Item(Me.lbXs, "selected")
    End Sub

    Private Sub btReload_Click(sender As Object, e As System.EventArgs) Handles btReload.Click
        Dim newSheet As Object
        Me.lbAllColumns.Items.Clear()

        If Me.cbSheetsList.SelectedIndex <> -1 Then
            If pWorksheet.Name <> Me.cbSheetsList.SelectedItem.ToString() Then 'new sheet selected clear all listboxes
                Me.lbXs.Items.Clear()
            End If
            newSheet = pWorkbook.Worksheets(Me.cbSheetsList.SelectedItem.ToString())
            Me.Populate(newSheet)
        Else
            Me.Populate(pWorksheet)
        End If
    End Sub

    Private Sub cbGruppingVar_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbGruppingVar.SelectedIndexChanged
        If Me.Tag = HelpTopic.PrincipalComponentAnalysis Then
            Me.RemovePcaAuxiliaryVariableFromAnalysisList(Me.GetSelectedPcaGroupingKey(), "grouping variable")
            Exit Sub
        End If

        If Me.Tag <> HelpTopic.DiscriminantAnalysis Then Exit Sub

        Dim groupingKey As String = Me.GetSelectedDiscriminantGroupingKey()
        If groupingKey = String.Empty Then Exit Sub

        Dim removed As Boolean = False
        For i As Integer = Me.lbXs.Items.Count - 1 To 0 Step -1
            If CStr(Me.lbXs.Items(i)) = groupingKey Then
                Me.lbXs.Items.RemoveAt(i)
                removed = True
            End If
        Next

        If removed Then
            MsgBox("The selected grouping variable was removed from the analysis-variable list because it cannot be used as both a predictor and a grouping variable.", vbInformation, "Discriminant Analysis")
        End If
    End Sub

    Private Sub cbRowLabel_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles cbRowLabel.SelectedIndexChanged
        If Me.Tag <> HelpTopic.PrincipalComponentAnalysis Then Exit Sub
        Me.RemovePcaAuxiliaryVariableFromAnalysisList(Me.GetSelectedPcaRowLabelKey(), "row label variable")
    End Sub

    Private Sub DiscriminantPriorModeChanged(sender As Object, e As System.EventArgs)
        Me.UpdateDiscriminantOptionStates()
    End Sub

    Private Sub DiscriminantValidationChanged(sender As Object, e As System.EventArgs)
        Me.UpdateDiscriminantOptionStates()
    End Sub

    Private NotInheritable Class MultivariateInputRun
        Friend Main As WindowsImportOperation
        Friend Centers As WindowsImportOperation
        Friend ReadOnly AuxiliaryColumns As New Dictionary(Of String, Integer)(StringComparer.Ordinal)
        Friend Sub Verify()
            Main.Verify()
            If Centers IsNot Nothing Then Centers.Verify()
        End Sub
    End Class

    Private Function PrepareMultivariateInputs(reference As String) As MultivariateInputRun
        Dim book = pWorkbook, sheet = pWorksheet
        Dim selectionStamp = CaptureMultivariateSelectionStamp()
        Dim inputs As New MultivariateInputRun()
        inputs.Main = ExcelDnaDataImporter.PrepareImports({reference}, {False}, book,
            checkpoint:=Sub()
                            If Me.IsDisposed OrElse Not Object.ReferenceEquals(pWorkbook, book) OrElse Not Object.ReferenceEquals(pWorksheet, sheet) OrElse
                                CaptureMultivariateSelectionStamp() <> selectionStamp Then
                                Throw New ArgumentException("The selected multivariate input changed; refresh the selection.")
                            End If
                        End Sub, preserveLegacyTypedCells:=Me.Tag = HelpTopic.DiscriminantAnalysis)
        Dim keys As New List(Of String)
        If Me.Tag = HelpTopic.PrincipalComponentAnalysis Then
            keys.Add(GetSelectedPcaRowLabelKey())
            keys.Add(GetSelectedPcaGroupingKey())
        ElseIf Me.Tag = HelpTopic.DiscriminantAnalysis Then
            keys.Add(GetSelectedDiscriminantRowLabelKey())
        ElseIf Me.Tag = HelpTopic.KMeansClustering OrElse Me.Tag = HelpTopic.HierarchicalClustering Then
            keys.Add(GetSelectedKMeansRowLabelKey())
        End If
        Dim first = WindowsInputRanges.Areas(inputs.Main.PlannedSelection(0)(0), sheet.Name)(0)
        For Each key In keys.Where(Function(value) value <> String.Empty).Distinct(StringComparer.Ordinal)
            If AllColumnsInfo Is Nothing OrElse Not AllColumnsInfo.ContainsKey(key) Then Throw New ArgumentException("The selected auxiliary variable is unavailable.")
            inputs.AuxiliaryColumns.Add(key, AllColumnsInfo(key).ColumnNumber)
            'Reserve the selected data interval, not the label column's own occupied extent.
            inputs.Main.AddAuxiliaryRange(first.RowCount, 1)
        Next
        If Me.Tag = HelpTopic.KMeansClustering AndAlso GetSelectedKMeansInitialization() = KMeansInitializationMethod.UserSpecifiedCenters Then
            Dim address = Me.refKmeansCenters.InputAddress(), centerBook = Me.refKmeansCenters.ExcelWorkBook
            If String.IsNullOrWhiteSpace(address) OrElse centerBook Is Nothing Then Throw New ArgumentException("Please provide a worksheet range for the user-specified starting centers.")
            Dim capturedCenters = WindowsInputRanges.CaptureInputContext({Me.refKmeansCenters})
            inputs.Centers = ExcelDnaDataImporter.PrepareImports({address}, {True}, centerBook,
                checkpoint:=Sub()
                                capturedCenters()
                                If Me.IsDisposed OrElse Not Object.ReferenceEquals(Me.refKmeansCenters.ExcelWorkBook, centerBook) OrElse
                                    Not String.Equals(Me.refKmeansCenters.InputAddress(), address, StringComparison.Ordinal) Then
                                    Throw New ArgumentException("The selected starting-centers input changed; refresh the selection.")
                                End If
                            End Sub)
            If inputs.Centers.PlannedSelection(0).Length <> Me.lbXs.Items.Count Then
                Throw New ArgumentException("The starting-centers range must have one column for each selected analysis variable.")
            End If
            For Each selected In inputs.Centers.PlannedSelection(0)
                Dim area = WindowsInputRanges.Areas(selected, "Centers")(0)
                inputs.Main.AddAuxiliaryRange(area.RowCount, area.ColumnCount)
            Next
        End If
        inputs.Verify()
        Return inputs
    End Function

    Private Function CaptureMultivariateSelectionStamp() As String
        Dim values As New List(Of String)(Me.lbXs.Items.Cast(Of Object)().Select(Function(value) CStr(value)))
        values.Add(CStr(Me.Tag))
        values.Add(GetSelectedPcaRowLabelKey())
        values.Add(GetSelectedPcaGroupingKey())
        values.Add(GetSelectedDiscriminantGroupingKey())
        If Me.Tag = HelpTopic.DiscriminantAnalysis Then
            values.Add(GetSelectedDiscriminantRowLabelKey())
            values.AddRange({CStr(Me.cbDAMethod.SelectedIndex), CStr(Me.cbDAStandardization.SelectedIndex),
                CStr(Me.cbDAMissingPolicy.SelectedIndex), CStr(Me.cbDAPriors.SelectedIndex), CStr(Me.cbDAValidation.SelectedIndex),
                Me.tbDARegularization.Text, CStr(Me.nudDAFolds.Value), CStr(Me.tbDAHoldoutFraction.Value),
                CStr(Me.ckDAStratified.Checked), Me.tbDASeed.Text, Me.tbDAUserPriors.Text})
        End If
        values.Add(GetSelectedKMeansRowLabelKey())
        values.Add(Me.ckFirstRow.Checked.ToString())
        Return String.Concat(values.Select(Function(value) value.Length.ToString(Globalization.CultureInfo.InvariantCulture) & ":" & value))
    End Function

    Private Function GetData(ByRef inputs As MultivariateInputRun) As DataObj
        Dim MyData As DataObj = New DataObj
        Dim keys As New List(Of String)
        For i = 0 To Me.lbXs.Items.Count - 1 'X vars
            keys.Add(CStr(Me.lbXs.Items(i)))
        Next

        If keys.Count = 0 Then
            Throw New ArgumentException("Please select at least one analysis variable.")
        End If

        If Me.Tag = HelpTopic.PrincipalComponentAnalysis Then
            Dim rowLabelKey As String = Me.GetSelectedPcaRowLabelKey()
            Dim groupingKey As String = Me.GetSelectedPcaGroupingKey()

            MultivariateWorkflowPolicy.ValidateAuxiliaryRoles(keys, rowLabelKey, groupingKey, True)
        End If

        If Me.Tag = HelpTopic.KMeansClustering OrElse Me.Tag = HelpTopic.HierarchicalClustering OrElse Me.Tag = HelpTopic.FactorAnalysis Then
            Dim rowLabelKey As String = Me.GetSelectedKMeansRowLabelKey()
            MultivariateWorkflowPolicy.ValidateAuxiliaryRoles(keys, rowLabelKey, String.Empty, False)

            'Keep missing values in the imported matrix so the clustering engine can apply
            'its own missing-value policy (error vs. listwise deletion).
            MyData.bAllowMissing = True
        End If

        Dim ref As String = BuildExcelRefList(pWorksheet, keys, Me.VariableColumnsInfo)
        If String.IsNullOrWhiteSpace(ref) Then
            Throw New ArgumentException("No valid worksheet reference could be constructed from the selected analysis variables.")
        End If

        inputs = PrepareMultivariateInputs(ref)
        inputs.Verify()
        If Me.Tag = HelpTopic.MultipleCorrespondenceAnalysis Then
            WindowsMultivariateWorkflowAdapter.ImportMca(inputs.Main, MyData, Me.ckFirstRow.Checked)
        Else
            inputs.Main.ImportInto(0, MyData)
        End If
        inputs.Main.ConfirmInput()

        Return MyData
    End Function

    Private Function GetDiscriminantData() As MultivariateInputRun
        If Me.AllColumnsInfo Is Nothing Then
            Throw New InvalidOperationException("The worksheet columns have not been populated.")
        End If

        Dim groupingKey As String = Me.GetSelectedDiscriminantGroupingKey()
        If groupingKey = String.Empty Then
            Throw New ArgumentException("Please select a grouping variable.")
        End If

        Dim predictorKeys As New List(Of String)
        For i As Integer = 0 To Me.lbXs.Items.Count - 1
            predictorKeys.Add(CStr(Me.lbXs.Items(i)))
        Next

        If predictorKeys.Count = 0 Then
            Throw New ArgumentException("Please select at least one analysis variable.")
        End If

        MultivariateWorkflowPolicy.ValidateAuxiliaryRoles(predictorKeys, Me.GetSelectedDiscriminantRowLabelKey(), groupingKey, True)

        Dim importKeys As New List(Of String)
        importKeys.Add(groupingKey)
        For Each key As String In predictorKeys
            importKeys.Add(key)
        Next

        Dim ref As String = BuildExcelRefList(pWorksheet, importKeys, Me.AllColumnsInfo)
        If String.IsNullOrWhiteSpace(ref) Then
            Throw New ArgumentException("No valid worksheet reference could be constructed from the selected discriminant-analysis variables.")
        End If

        Return PrepareMultivariateInputs(ref)
    End Function

    Sub Populate(Optional ws As Object = Nothing)
        Dim VarRng As Object, ws_temp As Object
        If ws IsNot Nothing Then
            pWorksheet = ws
            pWorkbook = ws.parent
        End If

        Dim FinalCol = LastColumnInSheet(pWorksheet)
        Dim MaxRows = MaxRowsInSheet(pWorksheet)
        VarRng = pWorksheet.Range(pWorksheet.Cells(1, 1), pWorksheet.Cells(1, FinalCol)) 'Create range object to contain variable names

        If Me.Tag = HelpTopic.MultipleCorrespondenceAnalysis Then
            'we accept character columns
            Me.VariableColumnsInfo = VarNamesToLBox(VarRng, MaxRows, Me.lbAllColumns, False)
        Else
            Me.VariableColumnsInfo = VarNamesToLBox(VarRng, MaxRows, Me.lbAllColumns)
        End If

        Me.AllColumnsInfo = Nothing
        If Me.Tag = HelpTopic.PrincipalComponentAnalysis OrElse
            Me.Tag = HelpTopic.KMeansClustering OrElse
            Me.Tag = HelpTopic.HierarchicalClustering OrElse
            Me.Tag = HelpTopic.DiscriminantAnalysis Then

            Dim sink As New System.Windows.Forms.ListBox()
            Me.AllColumnsInfo = VarNamesToLBox(VarRng, MaxRows, sink, False)

            If Me.Tag = HelpTopic.PrincipalComponentAnalysis Then Me.PopulatePcaAuxiliaryItems()
            If Me.Tag = HelpTopic.KMeansClustering OrElse Me.Tag = HelpTopic.HierarchicalClustering Then Me.PopulateKMeansRowLabelItems()

            If Me.Tag = HelpTopic.DiscriminantAnalysis Then
                Me.PopulateDiscriminantGroupingItems()
                Me.PopulateOptionalDiscriminantRowLabelItems()
            End If
        End If

        Me.cbSheetsList.Items.Clear()
        For Each ws_temp In pWorkbook.Worksheets
            Me.cbSheetsList.Items.Add(ws_temp.name)
        Next
        Me.cbSheetsList.SelectedIndex = Me.cbSheetsList.FindStringExact(Me.pWorkbook.ActiveSheet.name)
    End Sub

    '--------------------------------------------------------------------------
    ' PCA score-plot row-label/grouping helpers
    '--------------------------------------------------------------------------
    Private Sub PopulatePcaAuxiliaryItems()
        Me.PopulatePcaAuxiliaryCombo(Me.cbGruppingVar)
        Me.PopulatePcaAuxiliaryCombo(Me.cbRowLabel)
    End Sub

    Private Sub PopulatePcaAuxiliaryCombo(combo As System.Windows.Forms.ComboBox)
        If combo Is Nothing Then Exit Sub

        Dim previous As String = String.Empty
        If combo.SelectedItem IsNot Nothing Then previous = CStr(combo.SelectedItem)

        combo.Items.Clear()
        combo.Items.Add("(none)")

        If Me.AllColumnsInfo IsNot Nothing Then
            Dim infos As New List(Of VarColumnInfo)
            For Each kvp In Me.AllColumnsInfo
                infos.Add(kvp.Value)
            Next
            infos.Sort(Function(a As VarColumnInfo, b As VarColumnInfo) a.ColumnNumber.CompareTo(b.ColumnNumber))

            For Each info As VarColumnInfo In infos
                combo.Items.Add(info.DisplayText)
            Next
        End If

        If previous <> String.Empty AndAlso combo.Items.Contains(previous) Then
            combo.SelectedItem = previous
        ElseIf combo.Items.Count > 0 Then
            combo.SelectedIndex = 0
        End If
    End Sub

    Private Function GetSelectedPcaRowLabelKey() As String
        Return Me.GetSelectedPcaAuxiliaryKey(Me.cbRowLabel)
    End Function

    Private Function GetSelectedPcaGroupingKey() As String
        Return Me.GetSelectedPcaAuxiliaryKey(Me.cbGruppingVar)
    End Function

    Private Function GetSelectedPcaAuxiliaryKey(combo As System.Windows.Forms.ComboBox) As String
        If combo Is Nothing OrElse combo.SelectedIndex <= 0 OrElse combo.SelectedItem Is Nothing Then Return String.Empty
        Return CStr(combo.SelectedItem)
    End Function

    Private Function GetSelectedPcaRowLabels(MyData As DataObj, inputs As MultivariateInputRun) As String()
        Dim key As String = Me.GetSelectedPcaRowLabelKey()
        If key = String.Empty Then Return Nothing
        Return Me.ReadPcaAuxiliaryColumn(MyData, key, True, inputs)
    End Function

    Private Function GetSelectedPcaGroups(MyData As DataObj, inputs As MultivariateInputRun) As (Labels As String(), Keys As String())
        Dim key As String = Me.GetSelectedPcaGroupingKey()
        If key = String.Empty Then Return (Nothing, Nothing)
        If Not inputs.AuxiliaryColumns.ContainsKey(key) Then Throw New ArgumentException("The selected auxiliary variable changed; refresh the selection.")
        Return ReadPcaGroups(MyData.RowIds, inputs.AuxiliaryColumns(key), AddressOf inputs.Verify,
            Function(row, selectedColumn) Me.pWorksheet.Cells(row, selectedColumn).Value,
            WindowsWorksheetIo.Identity(Me.pWorkbook), WindowsWorksheetIo.Identity(Me.pWorksheet))
    End Function

    Friend Shared Function ReadPcaGroups(rowIds As Integer(), column As Integer, verify As System.Action,
                                        readValue As Func(Of Integer, Integer, Object),
                                        Optional bookId As String = Nothing, Optional sheetId As String = Nothing) As (Labels As String(), Keys As String())
        Dim keys As New List(Of String)
        Dim labels = ReadAuxiliaryLabels(rowIds, column, True, False, verify, readValue, bookId, sheetId,
            Sub(value, row, sourceColumn) keys.Add(PcaGroupingKey(value)))
        If labels Is Nothing Then Return (Nothing, Nothing)
        Return (labels, keys.ToArray())
    End Function

    Private Shared Function PcaGroupingKey(raw As Object) As String
        'The original Excel Value provides text, numeric, logical and date variants.
        'Map dates to their numeric serials while the existing reader supplies captions.
        Dim value = If(TypeOf raw Is Date, CObj(DirectCast(raw, Date).ToOADate()), raw)
        Dim cell = ExcelDnaSharedApplicationAdapter.ToSnapshotCell(value, Nothing, 0, 0)
        If cell.Kind = SpreadsheetCellKind.Blank OrElse cell.Kind = SpreadsheetCellKind.CellError OrElse
            (cell.Kind = SpreadsheetCellKind.Text AndAlso String.IsNullOrWhiteSpace(cell.TextValue)) Then Return "M"
        Return New SpreadsheetCategoryValue(cell).Key
    End Function

    Private Function ReadPcaAuxiliaryColumn(MyData As DataObj, key As String,
                                            useRowIdForBlank As Boolean, inputs As MultivariateInputRun) As String()
        If MyData Is Nothing Then Throw New ArgumentNullException(NameOf(MyData))
        If Not inputs.AuxiliaryColumns.ContainsKey(key) Then Throw New ArgumentException("The selected auxiliary variable changed; refresh the selection.")
        Dim column = inputs.AuxiliaryColumns(key)
        Return ReadAuxiliaryLabels(MyData.RowIds, column, True, useRowIdForBlank, AddressOf inputs.Verify,
            Function(row, selectedColumn) Me.pWorksheet.Cells(row, selectedColumn).Value,
            WindowsWorksheetIo.Identity(Me.pWorkbook), WindowsWorksheetIo.Identity(Me.pWorksheet))
    End Function

    'Preserve the existing .Value and CStr label policy without changing numeric admission.
    Friend Shared Function ReadAuxiliaryLabels(rowIds As Integer(), column As Integer, pcaPolicy As Boolean,
                                               useRowIdForBlank As Boolean, verify As System.Action,
                                               readValue As Func(Of Integer, Integer, Object),
                                               Optional bookId As String = Nothing, Optional sheetId As String = Nothing,
                                               Optional validateRaw As Action(Of Object, Integer, Integer) = Nothing) As String()
        If rowIds Is Nothing Then Throw New ArgumentNullException(NameOf(rowIds))
        If readValue Is Nothing Then Throw New ArgumentNullException(NameOf(readValue))
        rowIds = CType(rowIds.Clone(), Integer())
        If column<1 OrElse column>SpreadsheetRangeAddress.ExcelMaxColumns OrElse rowIds.Any(Function(row) row<1 OrElse row>SpreadsheetRangeAddress.ExcelMaxRows) Then Throw New ArgumentException("The selected auxiliary source coordinates are invalid.")
        verify?.Invoke()
        If rowIds.Length = 0 Then Return Array.Empty(Of String)()
        Dim input = WindowsWorksheetIo.Capture().Input
        Dim reservation = input.BeginAcquisition()
        Dim extract As WorksheetCellPrefix
        If input.Maximum.HasValue AndAlso Not String.IsNullOrEmpty(bookId) AndAlso Not String.IsNullOrEmpty(sheetId) Then
            Dim key = Tuple.Create(bookId, sheetId, column)
            Dim positions = reservation.AdmitColumnRoles(1, Enumerable.Repeat(key, rowIds.Length).ToArray(), rowIds)
            extract = New WorksheetCellPrefix(rowIds.Length, 1, positions.Retained)
        Else
            extract = New WorksheetCellPrefix(rowIds.Length, 1, reservation.Remaining)
            reservation.Consume(extract.Retained)
        End If
        Dim labels(extract.CompleteRows - 1) As String
        For index = 0 To extract.CompleteRows - 1
            verify?.Invoke()
            Dim raw As Object
            Try
                raw = readValue(rowIds(index), column)
            Catch ex As System.Runtime.InteropServices.COMException
                Throw New ArgumentException("The selected auxiliary input could not be read; refresh its worksheet selection.", ex)
            End Try
            If Not extract.WasTruncated Then validateRaw?.Invoke(raw, rowIds(index), column)
            Dim text As String = String.Empty
            Try
                If raw IsNot Nothing Then text = CStr(raw)
            Catch
            End Try
            If pcaPolicy Then
                labels(index) = MultivariateWorkflowPolicy.PcaAuxiliaryLabel(text.Trim(), rowIds(index), useRowIdForBlank)
            Else
                labels(index) = MultivariateWorkflowPolicy.ObservationLabel(text, rowIds(index))
            End If
        Next
        verify?.Invoke()
        If extract.WasTruncated Then
            WindowsWorksheetIo.ConfirmInput($"Input truncated for the auxiliary labels in column {SpreadsheetRangeAddress.ColumnLetters(column)}. Read {extract.Retained:N0} of {extract.Requested:N0} label positions. The optional labels are omitted because the retained set cannot label every admitted observation. Increase Input under Options to include the labels.")
            verify?.Invoke()
        End If
        input.CommitAcquisition(reservation)
        Return If(extract.WasTruncated, Nothing, labels)
    End Function

    Private Sub RemovePcaAuxiliaryVariableFromAnalysisList(key As String, roleName As String)
        If key = String.Empty Then Exit Sub

        Dim removed As Boolean = False
        For i As Integer = Me.lbXs.Items.Count - 1 To 0 Step -1
            If CStr(Me.lbXs.Items(i)) = key Then
                Me.lbXs.Items.RemoveAt(i)
                removed = True
            End If
        Next

        If removed Then
            MsgBox("The selected " & roleName & " was removed from the analysis-variable list because PCA auxiliary variables are used only to identify/style observations and are not included in the PCA calculation.",
                   vbInformation,
                   "Principal Component Analysis")
        End If
    End Sub

    Private Sub PopulateKMeansRowLabelItems()
        If Me.cbRowLabel Is Nothing Then Exit Sub

        Dim previous As String = String.Empty
        If Me.cbRowLabel.SelectedItem IsNot Nothing Then previous = CStr(Me.cbRowLabel.SelectedItem)

        Me.cbRowLabel.Items.Clear()
        Me.cbRowLabel.Items.Add("(none)")

        If Me.AllColumnsInfo IsNot Nothing Then
            Dim infos As New List(Of VarColumnInfo)
            For Each kvp In Me.AllColumnsInfo
                infos.Add(kvp.Value)
            Next
            infos.Sort(Function(a As VarColumnInfo, b As VarColumnInfo) a.ColumnNumber.CompareTo(b.ColumnNumber))

            For Each info As VarColumnInfo In infos
                Me.cbRowLabel.Items.Add(info.DisplayText)
            Next
        End If

        If previous <> String.Empty AndAlso Me.cbRowLabel.Items.Contains(previous) Then
            Me.cbRowLabel.SelectedItem = previous
        Else
            Me.cbRowLabel.SelectedIndex = 0
        End If
    End Sub

    Private Function GetSelectedKMeansRowLabelKey() As String
        If Me.cbRowLabel Is Nothing OrElse Me.cbRowLabel.SelectedIndex <= 0 OrElse Me.cbRowLabel.SelectedItem Is Nothing Then
            Return String.Empty
        End If
        Return CStr(Me.cbRowLabel.SelectedItem)
    End Function

    Private Function GetSelectedKMeansRowLabels(MyData As DataObj, inputs As MultivariateInputRun) As String()
        Dim key As String = Me.GetSelectedKMeansRowLabelKey()
        If key = String.Empty Then Return Nothing
        If Not inputs.AuxiliaryColumns.ContainsKey(key) Then Throw New ArgumentException("The selected row-label variable changed; refresh the selection.")
        Return ReadAuxiliaryLabels(MyData.RowIds, inputs.AuxiliaryColumns(key), False, True, AddressOf inputs.Verify,
            Function(row, selectedColumn) Me.pWorksheet.Cells(row, selectedColumn).Value,
            WindowsWorksheetIo.Identity(Me.pWorkbook), WindowsWorksheetIo.Identity(Me.pWorksheet))
    End Function

    Private Sub KMeansInitializationChanged(sender As Object, e As System.EventArgs)
        Dim useUserCenters As Boolean = (Me.GetSelectedKMeansInitialization() = Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod.UserSpecifiedCenters)
        If Me.refKmeansCenters IsNot Nothing Then Me.refKmeansCenters.Enabled = useUserCenters
        If Me.nudKmeansStarts IsNot Nothing Then Me.nudKmeansStarts.Enabled = Not useUserCenters
    End Sub

    Private Function GetSelectedKMeansInitialization() As Global.BESHStatNG.Core.Multivariate.KMeansInitializationMethod
        Return MultivariateLegacyChoices.GetSelectedKMeansInitialization(Me.cbKmeansInitialization.SelectedIndex)
    End Function

    Private Function GetSelectedKMeansDistanceMetric() As Global.BESHStatNG.Core.Multivariate.KMeansDistanceMetric
        Return MultivariateLegacyChoices.GetSelectedKMeansDistanceMetric(Me.cbKmeansDistance.SelectedIndex)
    End Function

    Private Function GetSelectedKMeansStandardization() As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        Return MultivariateLegacyChoices.GetSelectedKMeansStandardization(Me.cbKmeansStandardization.SelectedIndex)
    End Function

    Private Function GetSelectedKMeansMissingPolicy() As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        Return MultivariateLegacyChoices.GetSelectedKMeansMissingPolicy(Me.cbKmeansMissingPolicy.SelectedIndex)
    End Function

    Private Function GetSelectedKMeansEmptyClusterHandling() As Global.BESHStatNG.Core.Multivariate.EmptyClusterHandlingStrategy
        Return MultivariateLegacyChoices.GetSelectedKMeansEmptyClusterHandling(Me.cbKmeansEmptyCluster.SelectedIndex)
    End Function

    Private Function BuildKMeansInputDataTable(MyData As DataObj, rowLabels() As String) As Object(,)
        Return MultivariateWorkflowPolicy.ClusterInputTable(MyData.FinalData, MyData.varNames, MyData.RowIds, rowLabels)
    End Function

    Friend Shared Function ImportKMeansStartingCenters(expectedClusters As Integer,
                                             expectedVariables As Integer, operation As WindowsImportOperation) As Double(,)
        If operation Is Nothing Then Throw New ArgumentException("Please provide a worksheet range for the user-specified starting centers.")
        operation.Verify()
        Dim centersData As New DataObj
        operation.ImportInto(0, centersData)
        operation.ConfirmInput()

        If centersData.bZeroValid Then
            Throw New ArgumentException("The user-specified starting-centers range does not contain any valid numeric observations.")
        End If

        If centersData.nRows <> expectedClusters Then
            Throw New ArgumentException(
                $"The user-specified starting-centers range must contain exactly {expectedClusters} row(s), one for each requested cluster.")
        End If

        If centersData.nCols <> expectedVariables Then
            Throw New ArgumentException(
                $"The user-specified starting-centers range must contain exactly {expectedVariables} column(s), one for each selected analysis variable.")
        End If

        Return centersData.DataDbl
    End Function

    Private Sub HierarchicalDistanceChanged(sender As Object, e As System.EventArgs)
        Dim useMinkowski As Boolean = (Me.GetSelectedHierarchicalDistanceMetric() = Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric.Minkowski)
        If Me.lblHierarchicalMinkowskiPower IsNot Nothing Then Me.lblHierarchicalMinkowskiPower.Enabled = useMinkowski
        If Me.tbHierarchicalMinkowskiPower IsNot Nothing Then Me.tbHierarchicalMinkowskiPower.Enabled = useMinkowski
    End Sub

    Private Sub HierarchicalMembershipModeChanged(sender As Object, e As System.EventArgs)
        Dim byClusters As Boolean = (Me.optHierarchicalCutByClusters IsNot Nothing AndAlso Me.optHierarchicalCutByClusters.Checked)
        If Me.nudHierarchicalClusters IsNot Nothing Then Me.nudHierarchicalClusters.Enabled = byClusters
        If Me.tbHierarchicalCutHeight IsNot Nothing Then Me.tbHierarchicalCutHeight.Enabled = Not byClusters
    End Sub

    Private Function GetSelectedHierarchicalLinkage() As Global.BESHStatNG.Core.Multivariate.HierarchicalLinkageMethod
        Return MultivariateLegacyChoices.GetSelectedHierarchicalLinkage(Me.cbHierarchicalLinkage.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalDistanceMetric() As Global.BESHStatNG.Core.Multivariate.HierarchicalDistanceMetric
        Return MultivariateLegacyChoices.GetSelectedHierarchicalDistanceMetric(Me.cbHierarchicalDistance.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalStandardization() As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        Return MultivariateLegacyChoices.GetSelectedHierarchicalStandardization(Me.cbHierarchicalStandardization.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalMissingPolicy() As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        Return MultivariateLegacyChoices.GetSelectedHierarchicalMissingPolicy(Me.cbHierarchicalMissingPolicy.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalMembershipMode() As Global.BESHStatNG.Core.Multivariate.HierarchicalMembershipDisplayMode
        Return MultivariateLegacyChoices.GetSelectedHierarchicalMembershipMode(Me.optHierarchicalCutByHeight IsNot Nothing AndAlso Me.optHierarchicalCutByHeight.Checked)
    End Function

    Private Function GetSelectedHierarchicalDendrogramHeightMode() As Global.BESHStatNG.Core.Multivariate.DendrogramHeightMode
        Return MultivariateLegacyChoices.GetSelectedHierarchicalDendrogramHeightMode(Me.cbHierarchicalHeightMode.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalDendrogramOrientation() As Global.BESHStatNG.Core.Multivariate.DendrogramOrientation
        Return MultivariateLegacyChoices.GetSelectedHierarchicalDendrogramOrientation(Me.cbHierarchicalOrientation.SelectedIndex)
    End Function

    Private Function GetSelectedHierarchicalDendrogramLabelMode() As Global.BESHStatNG.Core.Multivariate.DendrogramLabelMode
        Return MultivariateLegacyChoices.GetSelectedHierarchicalDendrogramLabelMode(Me.cbHierarchicalLabelMode.SelectedIndex)
    End Function

    '--------------------------------------------------------------------------
    ' Factor Analysis
    '--------------------------------------------------------------------------
    Private Sub FactorAnalysisExtractionChanged(sender As Object, e As System.EventArgs)
        Dim method = Me.GetSelectedFAExtractionMethod()
        Dim needsCommunalityStart As Boolean = (method <> Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod.PrincipalComponents)

        If Me.cbFACommunalityInit IsNot Nothing Then Me.cbFACommunalityInit.Enabled = needsCommunalityStart
    End Sub

    Private Sub FactorAnalysisRotationChanged(sender As Object, e As System.EventArgs)
        Dim rotation = Me.GetSelectedFARotationMethod()
        Dim hasRotation As Boolean = (rotation <> Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.None)
        Dim isPromax As Boolean = (rotation = Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod.Promax)

        If Me.ckFAKaiserNormalization IsNot Nothing Then Me.ckFAKaiserNormalization.Enabled = hasRotation
        If Me.lblFAPromaxPower IsNot Nothing Then Me.lblFAPromaxPower.Enabled = isPromax
        If Me.nudFAPromaxPower IsNot Nothing Then Me.nudFAPromaxPower.Enabled = isPromax
    End Sub

    Private Sub FactorAnalysisRetentionChanged(sender As Object, e As System.EventArgs)
        If Me.nudFAFactors IsNot Nothing Then Me.nudFAFactors.Enabled = Me.optFAExtractFixed.Checked
        If Me.nudFAEigen IsNot Nothing Then Me.nudFAEigen.Enabled = Me.optFAExtractEigen.Checked
        If Me.nudFAVariance IsNot Nothing Then Me.nudFAVariance.Enabled = Me.optFAExtractVariance.Checked
    End Sub

    Private Function GetSelectedFAMatrixType() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMatrixType
        Return MultivariateLegacyChoices.GetSelectedFAMatrixType(Me.optFACovariance.Checked)
    End Function

    Private Function GetSelectedFAExtractionMethod() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisExtractionMethod
        Return MultivariateLegacyChoices.GetSelectedFAExtractionMethod(Me.cbFAExtraction.SelectedIndex)
    End Function

    Private Function GetSelectedFARetentionMethod() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRetentionMethod
        Return MultivariateLegacyChoices.GetSelectedFARetentionMethod(Me.optFAExtractEigen.Checked, Me.optFAExtractVariance.Checked)
    End Function

    Private Function GetSelectedFARetentionValue() As Double
        Return MultivariateWorkflowPolicy.FactorRetentionValue(Me.optFAExtractEigen.Checked, Me.optFAExtractVariance.Checked,
            CDbl(Me.nudFAEigen.Value), CDbl(Me.nudFAVariance.Value), CDbl(Me.nudFAFactors.Value))
    End Function

    Private Function GetSelectedFARotationMethod() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisRotationMethod
        Return MultivariateLegacyChoices.GetSelectedFARotationMethod(Me.cbFARotation.SelectedIndex)
    End Function

    Private Function GetSelectedFAScoreMethod() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisScoreMethod
        Return MultivariateLegacyChoices.GetSelectedFAScoreMethod(Me.cbFAScoreMethod.SelectedIndex)
    End Function

    Private Function GetSelectedFACommunalityInitialization() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisCommunalityInitialization
        Return MultivariateLegacyChoices.GetSelectedFACommunalityInitialization(Me.cbFACommunalityInit.SelectedIndex)
    End Function

    Private Function GetSelectedFAMissingPolicy() As Global.BESHStatNG.Core.Multivariate.FactorAnalysisMissingValuePolicy
        Return MultivariateLegacyChoices.GetSelectedFAMissingPolicy(Me.cbFAMissingPolicy.SelectedIndex)
    End Function

    '--------------------------------------------------------------------------
    ' Discriminant analysis helpers
    '--------------------------------------------------------------------------
    Private Sub PopulateDiscriminantGroupingItems()
        Dim previous As String = String.Empty
        If Me.cbGruppingVar.SelectedItem IsNot Nothing Then previous = CStr(Me.cbGruppingVar.SelectedItem)

        Me.cbGruppingVar.Items.Clear()
        Me.cbGruppingVar.Items.Add("(select grouping variable)")

        If Me.AllColumnsInfo IsNot Nothing Then
            Dim infos As New List(Of VarColumnInfo)
            For Each kvp In Me.AllColumnsInfo
                infos.Add(kvp.Value)
            Next
            infos.Sort(Function(a As VarColumnInfo, b As VarColumnInfo) a.ColumnNumber.CompareTo(b.ColumnNumber))

            For Each info As VarColumnInfo In infos
                Me.cbGruppingVar.Items.Add(info.DisplayText)
            Next
        End If

        If previous <> String.Empty AndAlso Me.cbGruppingVar.Items.Contains(previous) Then
            Me.cbGruppingVar.SelectedItem = previous
        ElseIf Me.cbGruppingVar.Items.Count > 0 Then
            Me.cbGruppingVar.SelectedIndex = 0
        End If
    End Sub

    Private Function GetSelectedDiscriminantGroupingKey() As String
        If Me.cbGruppingVar Is Nothing OrElse Me.cbGruppingVar.SelectedIndex <= 0 OrElse Me.cbGruppingVar.SelectedItem Is Nothing Then
            Return String.Empty
        End If
        Return CStr(Me.cbGruppingVar.SelectedItem)
    End Function

    Private Function GetSelectedDiscriminantMethod() As Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysisMethod
        Return MultivariateLegacyChoices.GetSelectedDiscriminantMethod(CStr(Me.cbDAMethod.SelectedItem))
    End Function

    Private Function GetSelectedDiscriminantMissingPolicy() As Global.BESHStatNG.Core.Multivariate.ClusterMissingValuePolicy
        Return MultivariateLegacyChoices.GetSelectedDiscriminantMissingPolicy(CStr(Me.cbDAMissingPolicy.SelectedItem))
    End Function

    Private Function GetSelectedDiscriminantRowLabels(rowIds As Integer(), inputs As MultivariateInputRun) As String()
        Dim key As String = Me.GetSelectedDiscriminantRowLabelKey()
        If key = String.Empty Then Return Nothing
        If Not inputs.AuxiliaryColumns.ContainsKey(key) Then Throw New ArgumentException("The selected row-label variable changed; refresh the selection.")
        Return ReadAuxiliaryLabels(rowIds, inputs.AuxiliaryColumns(key), False, True, AddressOf inputs.Verify,
            Function(row, selectedColumn) Me.pWorksheet.Cells(row, selectedColumn).Value,
            WindowsWorksheetIo.Identity(Me.pWorkbook), WindowsWorksheetIo.Identity(Me.pWorksheet),
            AddressOf WindowsDiscriminantWorkflowAdapter.ValidateObservationLabel)
    End Function

    Private Function GetSelectedDiscriminantStandardization() As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode
        Return MultivariateLegacyChoices.GetSelectedDiscriminantStandardization(CStr(Me.cbDAStandardization.SelectedItem))
    End Function

    Private Sub PopulateOptionalDiscriminantRowLabelItems()
        Dim cb = Me.cbRowLabel
        If cb Is Nothing Then Exit Sub

        Dim previous As String = String.Empty
        If cb.SelectedItem IsNot Nothing Then previous = CStr(cb.SelectedItem)

        cb.Items.Clear()
        cb.Items.Add("(none)")

        If Me.AllColumnsInfo IsNot Nothing Then
            Dim infos As New List(Of VarColumnInfo)
            For Each kvp In Me.AllColumnsInfo
                infos.Add(kvp.Value)
            Next
            infos.Sort(Function(a As VarColumnInfo, b As VarColumnInfo) a.ColumnNumber.CompareTo(b.ColumnNumber))

            For Each info As VarColumnInfo In infos
                cb.Items.Add(info.DisplayText)
            Next
        End If

        If previous <> String.Empty AndAlso cb.Items.Contains(previous) Then
            cb.SelectedItem = previous
        Else
            cb.SelectedIndex = 0
        End If
    End Sub

    Private Function GetSelectedDiscriminantPriorMode() As Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode
        Return MultivariateLegacyChoices.GetSelectedDiscriminantPriorMode(If(Me.cbDAPriors Is Nothing OrElse Me.cbDAPriors.SelectedItem Is Nothing, String.Empty, CStr(Me.cbDAPriors.SelectedItem)))
    End Function

    Private Function GetSelectedDiscriminantValidationMode() As Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode
        Return MultivariateLegacyChoices.GetSelectedDiscriminantValidationMode(If(Me.cbDAValidation Is Nothing OrElse Me.cbDAValidation.SelectedItem Is Nothing, String.Empty, CStr(Me.cbDAValidation.SelectedItem)))
    End Function

    Private Function GetSelectedDiscriminantRandomSeed() As Integer
        Dim txt As String = Me.tbDASeed.Text
        If txt.Trim() = String.Empty Then Return Integer.MinValue
        Return ParseUiInteger(txt, "Random seed")
    End Function

    Private Function GetSelectedDiscriminantRegularization() As Double
        Dim txt As String = Me.tbDARegularization.Text
        If txt.Trim() = String.Empty Then Return 0.00000001
        Return ParseUiDouble(txt, "Covariance regularization")
    End Function

    Private Sub UpdateDiscriminantOptionStates()
        If Me.Tag <> HelpTopic.DiscriminantAnalysis Then Exit Sub

        Dim priorMode As Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode = Me.GetSelectedDiscriminantPriorMode()
        Dim validationMode As Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode = Me.GetSelectedDiscriminantValidationMode()

        Dim enableUserPriors As Boolean = (priorMode = Global.BESHStatNG.Core.Multivariate.DiscriminantPriorMode.UserSpecified)
        Me.tbDAUserPriors.Enabled = enableUserPriors
        Me.lblDAUserPriors.Enabled = enableUserPriors

        Dim enableFolds As Boolean = False
        Dim enableHoldout As Boolean = False
        Dim enableResamplingOptions As Boolean = False

        Select Case validationMode
            Case Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.KFold
                enableFolds = True
                enableResamplingOptions = True

            Case Global.BESHStatNG.Core.Multivariate.DiscriminantValidationMode.Holdout
                enableHoldout = True
                enableResamplingOptions = True

            Case Else
                ' None / Leave-one-out: keep all subordinate validation controls disabled.
        End Select

        Me.nudDAFolds.Enabled = enableFolds
        Me.lblDAFolds.Enabled = enableFolds

        Me.tbDAHoldoutFraction.Enabled = enableHoldout
        Me.lblDAHoldoutFraction.Enabled = enableHoldout

        Me.ckDAStratified.Enabled = enableResamplingOptions
        Me.tbDASeed.Enabled = enableResamplingOptions
        Me.lblDASeed.Enabled = enableResamplingOptions
    End Sub

    Private Function GetSelectedDiscriminantRowLabelKey() As String
        If Me.cbRowLabel Is Nothing OrElse Me.cbRowLabel.SelectedIndex <= 0 OrElse Me.cbRowLabel.SelectedItem Is Nothing Then
            Return String.Empty
        End If
        Return CStr(Me.cbRowLabel.SelectedItem)
    End Function

End Class
