<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class UibyID
    Inherits System.Windows.Forms.Form

    'UserControl overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(UibyID))
        Me.btCompute = New System.Windows.Forms.Button()
        Me.btnHelp = New System.Windows.Forms.Button()
        Me.TabControl1 = New System.Windows.Forms.TabControl()
        Me.TabPage1 = New System.Windows.Forms.TabPage()
        Me.grpOutput = New System.Windows.Forms.GroupBox()
        Me.RefEditOutput = New BESHStatNG.Excel2007RefEdit()
        Me.optWorkbook = New System.Windows.Forms.RadioButton()
        Me.optWorksheet = New System.Windows.Forms.RadioButton()
        Me.optOutputRange = New System.Windows.Forms.RadioButton()
        Me.grpInput = New System.Windows.Forms.GroupBox()
        Me.lblRefedit2 = New System.Windows.Forms.Label()
        Me.lblRefedit1 = New System.Windows.Forms.Label()
        Me.RefEdit1 = New BESHStatNG.Excel2007RefEdit()
        Me.RefEdit2 = New BESHStatNG.Excel2007RefEdit()
        Me.optByID = New System.Windows.Forms.RadioButton()
        Me.optByColumn = New System.Windows.Forms.RadioButton()
        Me.TabPage_Options = New System.Windows.Forms.TabPage()
        Me.TabPage_OptionsKruskalWallis = New System.Windows.Forms.TabPage()
        Me.lblKruskalWallisMethod = New System.Windows.Forms.Label()
        Me.cmbKruskalWallisMethod = New System.Windows.Forms.ComboBox()
        Me.lblKruskalWallisAdjustment = New System.Windows.Forms.Label()
        Me.cmbKruskalWallisAdjustment = New System.Windows.Forms.ComboBox()
        Me.lblKruskalWallisAdjustmentNote = New System.Windows.Forms.Label()
        Me.lblKruskalWallisAlpha = New System.Windows.Forms.Label()
        Me.btKruskalWallisReset = New System.Windows.Forms.Button()
        Me.ckDescriptiveStatistics_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.ckBoxPlot_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.grpHomogeneity_KruskalWallis = New System.Windows.Forms.GroupBox()
        Me.ckFlignerKilleen_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.ckSquaredRanks_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.ckLevene_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.ckBartlett_KruskalWallis = New System.Windows.Forms.CheckBox()
        Me.executionPanel = New System.Windows.Forms.TableLayoutPanel()
        Me.executionCancel = New System.Windows.Forms.Button()
        Me.executionLabel = New System.Windows.Forms.Label()
        Me.TabPage_OptionsNormality = New System.Windows.Forms.TabPage()
        Me.ckDescriptiveStatistics_Normality = New System.Windows.Forms.CheckBox()
        Me.ckBoxPlot_Normality = New System.Windows.Forms.CheckBox()
        Me.grpKolmogorovSmirnov = New System.Windows.Forms.GroupBox()
        Me.ckKolmogorovSmirnov = New System.Windows.Forms.CheckBox()
        Me.cmbKsNullMode = New System.Windows.Forms.ComboBox()
        Me.txtKsMean = New System.Windows.Forms.TextBox()
        Me.txtKsStandardDeviation = New System.Windows.Forms.TextBox()
        Me.cmbKsReplicates = New System.Windows.Forms.ComboBox()
        Me.lblKsMean = New System.Windows.Forms.Label()
        Me.lblKsStandardDeviation = New System.Windows.Forms.Label()
        Me.lblKsReplicates = New System.Windows.Forms.Label()
        Me.lblKsAlpha = New System.Windows.Forms.Label()
        Me.lblAlpha = New System.Windows.Forms.Label()
        Me.spinBtnAlpha = New System.Windows.Forms.NumericUpDown()
        Me.grpHomogeneityVariances = New System.Windows.Forms.GroupBox()
        Me.ckCochranC = New System.Windows.Forms.CheckBox()
        Me.ckLevene = New System.Windows.Forms.CheckBox()
        Me.ckBartlett = New System.Windows.Forms.CheckBox()
        Me.ckSquaredRanks = New System.Windows.Forms.CheckBox()
        Me.ckFlignerKilleen = New System.Windows.Forms.CheckBox()
        Me.ckWelch = New System.Windows.Forms.CheckBox()
        Me.grpANOVA1MCP = New System.Windows.Forms.GroupBox()
        Me.ckGamesHowell = New System.Windows.Forms.CheckBox()
        Me.ckBonferroni = New System.Windows.Forms.CheckBox()
        Me.ckLSD = New System.Windows.Forms.CheckBox()
        Me.ckTukey = New System.Windows.Forms.CheckBox()
        Me.ckBoxPlot = New System.Windows.Forms.CheckBox()
        Me.ckDescriptiveStatistics = New System.Windows.Forms.CheckBox()
        Me.ckEstimateOfShift = New System.Windows.Forms.CheckBox()
        Me.TabPage_OptionsDescriptive = New System.Windows.Forms.TabPage()
        Me.grpDescriptiveStat = New System.Windows.Forms.GroupBox()
        Me.ckRange = New System.Windows.Forms.CheckBox()
        Me.ckMax = New System.Windows.Forms.CheckBox()
        Me.ckMin = New System.Windows.Forms.CheckBox()
        Me.ckIQR = New System.Windows.Forms.CheckBox()
        Me.ckQ3 = New System.Windows.Forms.CheckBox()
        Me.ckQ1 = New System.Windows.Forms.CheckBox()
        Me.ckKurtosis = New System.Windows.Forms.CheckBox()
        Me.ckSkewness = New System.Windows.Forms.CheckBox()
        Me.ckSEM = New System.Windows.Forms.CheckBox()
        Me.ckSD = New System.Windows.Forms.CheckBox()
        Me.ckShapiroWilk = New System.Windows.Forms.CheckBox()
        Me.ckVariance = New System.Windows.Forms.CheckBox()
        Me.ckCV = New System.Windows.Forms.CheckBox()
        Me.ckMedian = New System.Windows.Forms.CheckBox()
        Me.ckMean = New System.Windows.Forms.CheckBox()
        Me.ckN = New System.Windows.Forms.CheckBox()
        Me.ckBoxPlot_Descriptive = New System.Windows.Forms.CheckBox()
        Me.TabPage_OptionsHistogram = New System.Windows.Forms.TabPage()
        Me.ckBoxPlot_Histogram = New System.Windows.Forms.CheckBox()
        Me.ckHistogramPrettyBreaks = New System.Windows.Forms.CheckBox()
        Me.ckCategoricalHistogramPrettyBreaks = New System.Windows.Forms.CheckBox()
        Me.ckOverlay = New System.Windows.Forms.CheckBox()
        Me.grpBinSize = New System.Windows.Forms.GroupBox()
        Me.optScott = New System.Windows.Forms.RadioButton()
        Me.optFreedmanDiaconis = New System.Windows.Forms.RadioButton()
        Me.optDoane = New System.Windows.Forms.RadioButton()
        Me.optSturges = New System.Windows.Forms.RadioButton()
        Me.ckDescriptive_Histogram = New System.Windows.Forms.CheckBox()
        Me.TabPage_OptionsNormalPlot = New System.Windows.Forms.TabPage()
        Me.ckDescriptive_NormalPlot = New System.Windows.Forms.CheckBox()
        Me.grpCharts_NormalPlot = New System.Windows.Forms.GroupBox()
        Me.ckDetrendedNormalPlot = New System.Windows.Forms.CheckBox()
        Me.ckNormalPlot = New System.Windows.Forms.CheckBox()
        Me.grpReferenceLine = New System.Windows.Forms.GroupBox()
        Me.optR = New System.Windows.Forms.RadioButton()
        Me.optOLS = New System.Windows.Forms.RadioButton()
        Me.optSPSS = New System.Windows.Forms.RadioButton()
        Me.grpNormalScores = New System.Windows.Forms.GroupBox()
        Me.optVanDerWaerden = New System.Windows.Forms.RadioButton()
        Me.optRankit = New System.Windows.Forms.RadioButton()
        Me.optBlom = New System.Windows.Forms.RadioButton()
        Me.TabPage_OptionsSymmetry = New System.Windows.Forms.TabPage()
        Me.ckSymmetryPlot = New System.Windows.Forms.CheckBox()
        Me.ckDescriptive_Symmetry = New System.Windows.Forms.CheckBox()
        Me.grpSymmetryTest = New System.Windows.Forms.GroupBox()
        Me.optCM = New System.Windows.Forms.RadioButton()
        Me.optMGG = New System.Windows.Forms.RadioButton()
        Me.TabPage_OptionsOutliers = New System.Windows.Forms.TabPage()
        Me.ckBoxPlot_Outliers = New System.Windows.Forms.CheckBox()
        Me.grpOutlierTests = New System.Windows.Forms.GroupBox()
        Me.lblAlphaOutliers = New System.Windows.Forms.Label()
        Me.spinBtnAlphaOutliers = New System.Windows.Forms.NumericUpDown()
        Me.optRosner = New System.Windows.Forms.RadioButton()
        Me.optGrubbs = New System.Windows.Forms.RadioButton()
        Me.ckDescriptive_Outliers = New System.Windows.Forms.CheckBox()
        Me.TabPage_OptionsUTT = New System.Windows.Forms.TabPage()
        Me.lblMarginHint_UTT = New System.Windows.Forms.Label()
        Me.tbMargin_UTT = New System.Windows.Forms.TextBox()
        Me.lblMargin_UTT = New System.Windows.Forms.Label()
        Me.grpVarianceModel_UTT = New System.Windows.Forms.GroupBox()
        Me.optVarianceEqual_UTT = New System.Windows.Forms.RadioButton()
        Me.optVarianceWelch_UTT = New System.Windows.Forms.RadioButton()
        Me.grpHypothesisType_UTT = New System.Windows.Forms.GroupBox()
        Me.optHypothesisEquivalence_UTT = New System.Windows.Forms.RadioButton()
        Me.optHypothesisNonInferiority_UTT = New System.Windows.Forms.RadioButton()
        Me.optHypothesisSuperiority_UTT = New System.Windows.Forms.RadioButton()
        Me.lblAlpha_UTT = New System.Windows.Forms.Label()
        Me.spinBtnAlpha_UTT = New System.Windows.Forms.NumericUpDown()
        Me.ckBoxPlot_UTT = New System.Windows.Forms.CheckBox()
        Me.ckDescriptiveStatistics_UTT = New System.Windows.Forms.CheckBox()
        Me.TabPage_OptionsCategoricalHistogram = New System.Windows.Forms.TabPage()
        Me.grpCatHistAppearance = New System.Windows.Forms.GroupBox()
        Me.cmbCatHistPalette = New System.Windows.Forms.ComboBox()
        Me.lblCatHistPalette = New System.Windows.Forms.Label()
        Me.nudCatHistSeriesOverlap = New System.Windows.Forms.NumericUpDown()
        Me.lblCatHistSeriesOverlap = New System.Windows.Forms.Label()
        Me.nudCatHistGapWidth = New System.Windows.Forms.NumericUpDown()
        Me.lblCatHistGapWidth = New System.Windows.Forms.Label()
        Me.grpCatHistPlotType = New System.Windows.Forms.GroupBox()
        Me.optCatHistComparativeVertical = New System.Windows.Forms.RadioButton()
        Me.optCatHistComparativeHorizontal = New System.Windows.Forms.RadioButton()
        Me.optCatHistDifferentSampleSizes = New System.Windows.Forms.RadioButton()
        Me.optCatHistStackedBar = New System.Windows.Forms.RadioButton()
        Me.optCatHistBarsWithLegend = New System.Windows.Forms.RadioButton()
        Me.grpCatHistBinSize = New System.Windows.Forms.GroupBox()
        Me.optCatHistScott = New System.Windows.Forms.RadioButton()
        Me.optCatHistFreedmanDiaconis = New System.Windows.Forms.RadioButton()
        Me.optCatHistDoan = New System.Windows.Forms.RadioButton()
        Me.optCatHistSturges = New System.Windows.Forms.RadioButton()
        Me.TabPage_OptionsViolin = New System.Windows.Forms.TabPage()
        Me.grpScalingDisplay = New System.Windows.Forms.GroupBox()
        Me.cbViolinConnectMeans = New System.Windows.Forms.CheckBox()
        Me.cbViolinConnectMinima = New System.Windows.Forms.CheckBox()
        Me.cbViolinConnectMaxima = New System.Windows.Forms.CheckBox()
        Me.cmdViolinTrimDensity = New System.Windows.Forms.CheckBox()
        Me.cmdViolinIndividualObs = New System.Windows.Forms.CheckBox()
        Me.cmdViolinMean = New System.Windows.Forms.CheckBox()
        Me.cmdViolinMedian = New System.Windows.Forms.CheckBox()
        Me.cbViolinInnerBoxPlot = New System.Windows.Forms.CheckBox()
        Me.cmdViolinScaling = New System.Windows.Forms.ComboBox()
        Me.lblViolinScaling = New System.Windows.Forms.Label()
        Me.grpViolinDensity = New System.Windows.Forms.GroupBox()
        Me.nudViolinDensityPoints = New System.Windows.Forms.NumericUpDown()
        Me.lblViolinDensityPoints = New System.Windows.Forms.Label()
        Me.nudViolinBandwidthAdjustment = New System.Windows.Forms.NumericUpDown()
        Me.lblViolinBandwidthAdjustment = New System.Windows.Forms.Label()
        Me.cmbViolinBandwidth = New System.Windows.Forms.ComboBox()
        Me.lblViolinBandwidth = New System.Windows.Forms.Label()
        Me.grpAppearnceViolin = New System.Windows.Forms.GroupBox()
        Me.nudViolinChartHeight = New System.Windows.Forms.NumericUpDown()
        Me.lblViolinChartHeight = New System.Windows.Forms.Label()
        Me.nudViolinChartWidth = New System.Windows.Forms.NumericUpDown()
        Me.lblViolinChartWidth = New System.Windows.Forms.Label()
        Me.cbViolinHorizontalGridlines = New System.Windows.Forms.CheckBox()
        Me.cbViolinOutline = New System.Windows.Forms.CheckBox()
        Me.cmbViolinPalette = New System.Windows.Forms.ComboBox()
        Me.lblViolinPalette = New System.Windows.Forms.Label()
        Me.nudViolinFillTransparency = New System.Windows.Forms.NumericUpDown()
        Me.lblViolinFillTransparency = New System.Windows.Forms.Label()
        Me.TabPage_OptionsBoxPlot = New System.Windows.Forms.TabPage()
        Me.grpBoxDisplay = New System.Windows.Forms.GroupBox()
        Me.ckBoxConnectMeans = New System.Windows.Forms.CheckBox()
        Me.cmdBoxIndividualObs = New System.Windows.Forms.CheckBox()
        Me.cmdBoxMean = New System.Windows.Forms.CheckBox()
        Me.ckDescriptiveStatistics_Box = New System.Windows.Forms.CheckBox()
        Me.grpAppearnceBox = New System.Windows.Forms.GroupBox()
        Me.nudBoxChartHeight = New System.Windows.Forms.NumericUpDown()
        Me.lblBoxChartHeight = New System.Windows.Forms.Label()
        Me.nudBoxChartWidth = New System.Windows.Forms.NumericUpDown()
        Me.lblBoxChartWidth = New System.Windows.Forms.Label()
        Me.cbBoxHorizontalGridlines = New System.Windows.Forms.CheckBox()
        Me.cbBoxOutline = New System.Windows.Forms.CheckBox()
        Me.cmbBoxPalette = New System.Windows.Forms.ComboBox()
        Me.lblBoxPalette = New System.Windows.Forms.Label()
        Me.nudBoxFillTransparency = New System.Windows.Forms.NumericUpDown()
        Me.lblBoxFillTransparency = New System.Windows.Forms.Label()
        Me.TabPage_CDFplot = New System.Windows.Forms.TabPage()
        Me.grpCDFReference = New System.Windows.Forms.GroupBox()
        Me.ckCDFExtendEmpirical = New System.Windows.Forms.CheckBox()
        Me.ckCDFPercentileLabels = New System.Windows.Forms.CheckBox()
        Me.txtCDFPercentiles = New System.Windows.Forms.TextBox()
        Me.lblCDFPercentiles = New System.Windows.Forms.Label()
        Me.ckCDFPercentileLines = New System.Windows.Forms.CheckBox()
        Me.grpCDFPlot = New System.Windows.Forms.GroupBox()
        Me.cmbCDFEmpiricalMethod = New System.Windows.Forms.ComboBox()
        Me.lblCDFEmpiricalMethod = New System.Windows.Forms.Label()
        Me.cmbCDFYScale = New System.Windows.Forms.ComboBox()
        Me.lblCDFYScale = New System.Windows.Forms.Label()
        Me.cmbCDFDistribution = New System.Windows.Forms.ComboBox()
        Me.lblCDFDistribution = New System.Windows.Forms.Label()
        Me.cmbCDFPlotType = New System.Windows.Forms.ComboBox()
        Me.lblCDFPlotType = New System.Windows.Forms.Label()
        Me.TabPage_CDFplotAppearance = New System.Windows.Forms.TabPage()
        Me.grpCDFAppearance = New System.Windows.Forms.GroupBox()
        Me.cmbCDFLegendMode = New System.Windows.Forms.ComboBox()
        Me.lblCDFLegendMode = New System.Windows.Forms.Label()
        Me.ckCDFShowLegend = New System.Windows.Forms.CheckBox()
        Me.optCDFSeparate = New System.Windows.Forms.RadioButton()
        Me.optCDFOverlay = New System.Windows.Forms.RadioButton()
        Me.nudCDFChartHeight = New System.Windows.Forms.NumericUpDown()
        Me.lblCDFChartHeight = New System.Windows.Forms.Label()
        Me.nudCDFChartWidth = New System.Windows.Forms.NumericUpDown()
        Me.lblCDFChartWidth = New System.Windows.Forms.Label()
        Me.ckCDFHorizontalGridlines = New System.Windows.Forms.CheckBox()
        Me.ckCDFVerticalGridlines = New System.Windows.Forms.CheckBox()
        Me.cmbCDFPalette = New System.Windows.Forms.ComboBox()
        Me.lblCDFPalette = New System.Windows.Forms.Label()
        Me.progressBarExactCalc = New System.Windows.Forms.ProgressBar()
        Me.ckDunnett = New System.Windows.Forms.CheckBox()
        Me.cmbDunnettControl = New System.Windows.Forms.ComboBox()
        Me.btDunnettChoices = New System.Windows.Forms.Button()
        Me.ckHsuMcb = New System.Windows.Forms.CheckBox()
        Me.cmbHsuMcbBest = New System.Windows.Forms.ComboBox()
        Me.TabControl1.SuspendLayout()
        Me.TabPage1.SuspendLayout()
        Me.grpOutput.SuspendLayout()
        Me.grpInput.SuspendLayout()
        Me.TabPage_Options.SuspendLayout()
        Me.TabPage_OptionsKruskalWallis.SuspendLayout()
        Me.grpHomogeneity_KruskalWallis.SuspendLayout()
        Me.executionPanel.SuspendLayout()
        Me.TabPage_OptionsNormality.SuspendLayout()
        Me.grpKolmogorovSmirnov.SuspendLayout()
        CType(Me.spinBtnAlpha, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.grpHomogeneityVariances.SuspendLayout()
        Me.grpANOVA1MCP.SuspendLayout()
        Me.TabPage_OptionsDescriptive.SuspendLayout()
        Me.grpDescriptiveStat.SuspendLayout()
        Me.TabPage_OptionsHistogram.SuspendLayout()
        Me.grpBinSize.SuspendLayout()
        Me.TabPage_OptionsNormalPlot.SuspendLayout()
        Me.grpCharts_NormalPlot.SuspendLayout()
        Me.grpReferenceLine.SuspendLayout()
        Me.grpNormalScores.SuspendLayout()
        Me.TabPage_OptionsSymmetry.SuspendLayout()
        Me.grpSymmetryTest.SuspendLayout()
        Me.TabPage_OptionsOutliers.SuspendLayout()
        Me.grpOutlierTests.SuspendLayout()
        CType(Me.spinBtnAlphaOutliers, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage_OptionsUTT.SuspendLayout()
        Me.grpVarianceModel_UTT.SuspendLayout()
        Me.grpHypothesisType_UTT.SuspendLayout()
        CType(Me.spinBtnAlpha_UTT, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage_OptionsCategoricalHistogram.SuspendLayout()
        Me.grpCatHistAppearance.SuspendLayout()
        CType(Me.nudCatHistSeriesOverlap, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudCatHistGapWidth, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.grpCatHistPlotType.SuspendLayout()
        Me.grpCatHistBinSize.SuspendLayout()
        Me.TabPage_OptionsViolin.SuspendLayout()
        Me.grpScalingDisplay.SuspendLayout()
        Me.grpViolinDensity.SuspendLayout()
        CType(Me.nudViolinDensityPoints, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudViolinBandwidthAdjustment, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.grpAppearnceViolin.SuspendLayout()
        CType(Me.nudViolinChartHeight, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudViolinChartWidth, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudViolinFillTransparency, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage_OptionsBoxPlot.SuspendLayout()
        Me.grpBoxDisplay.SuspendLayout()
        Me.grpAppearnceBox.SuspendLayout()
        CType(Me.nudBoxChartHeight, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudBoxChartWidth, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudBoxFillTransparency, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.TabPage_CDFplot.SuspendLayout()
        Me.grpCDFReference.SuspendLayout()
        Me.grpCDFPlot.SuspendLayout()
        Me.TabPage_CDFplotAppearance.SuspendLayout()
        Me.grpCDFAppearance.SuspendLayout()
        CType(Me.nudCDFChartHeight, System.ComponentModel.ISupportInitialize).BeginInit()
        CType(Me.nudCDFChartWidth, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.SuspendLayout()
        '
        'btCompute
        '
        Me.btCompute.Location = New System.Drawing.Point(375, 377)
        Me.btCompute.Name = "btCompute"
        Me.btCompute.Size = New System.Drawing.Size(92, 23)
        Me.btCompute.TabIndex = 1
        Me.btCompute.Text = "Compute"
        Me.btCompute.UseVisualStyleBackColor = True
        '
        'btnHelp
        '
        Me.btnHelp.Location = New System.Drawing.Point(294, 377)
        Me.btnHelp.Name = "btnHelp"
        Me.btnHelp.Size = New System.Drawing.Size(75, 23)
        Me.btnHelp.TabIndex = 2
        Me.btnHelp.Text = "Help"
        Me.btnHelp.UseVisualStyleBackColor = True
        '
        'TabControl1
        '
        Me.TabControl1.Controls.Add(Me.TabPage1)
        Me.TabControl1.Controls.Add(Me.TabPage_Options)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsNormality)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsKruskalWallis)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsDescriptive)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsHistogram)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsNormalPlot)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsSymmetry)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsOutliers)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsUTT)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsCategoricalHistogram)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsViolin)
        Me.TabControl1.Controls.Add(Me.TabPage_OptionsBoxPlot)
        Me.TabControl1.Controls.Add(Me.TabPage_CDFplot)
        Me.TabControl1.Controls.Add(Me.TabPage_CDFplotAppearance)
        Me.TabControl1.Location = New System.Drawing.Point(5, 7)
        Me.TabControl1.Name = "TabControl1"
        Me.TabControl1.SelectedIndex = 0
        Me.TabControl1.Size = New System.Drawing.Size(466, 364)
        Me.TabControl1.TabIndex = 3
        '
        'TabPage1
        '
        Me.TabPage1.Controls.Add(Me.grpOutput)
        Me.TabPage1.Controls.Add(Me.grpInput)
        Me.TabPage1.Location = New System.Drawing.Point(4, 25)
        Me.TabPage1.Name = "TabPage1"
        Me.TabPage1.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage1.Size = New System.Drawing.Size(458, 335)
        Me.TabPage1.TabIndex = 0
        Me.TabPage1.Text = "Input"
        Me.TabPage1.UseVisualStyleBackColor = True
        '
        'grpOutput
        '
        Me.grpOutput.Controls.Add(Me.RefEditOutput)
        Me.grpOutput.Controls.Add(Me.optWorkbook)
        Me.grpOutput.Controls.Add(Me.optWorksheet)
        Me.grpOutput.Controls.Add(Me.optOutputRange)
        Me.grpOutput.Location = New System.Drawing.Point(6, 170)
        Me.grpOutput.Name = "grpOutput"
        Me.grpOutput.Size = New System.Drawing.Size(442, 130)
        Me.grpOutput.TabIndex = 4
        Me.grpOutput.TabStop = False
        Me.grpOutput.Text = "Output"
        '
        'RefEditOutput
        '
        Me.RefEditOutput.Address = ""
        Me.RefEditOutput.BackColor = System.Drawing.Color.Transparent
        Me.RefEditOutput.Enabled = False
        Me.RefEditOutput.ExcelConnector = Nothing
        Me.RefEditOutput.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.RefEditOutput.ImageMinimized = CType(resources.GetObject("RefEditOutput.ImageMinimized"), System.Drawing.Image)
        Me.RefEditOutput.Location = New System.Drawing.Point(168, 16)
        Me.RefEditOutput.Margin = New System.Windows.Forms.Padding(4)
        Me.RefEditOutput.Name = "RefEditOutput"
        Me.RefEditOutput.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.RefEditOutput.Size = New System.Drawing.Size(267, 32)
        Me.RefEditOutput.TabIndex = 3
        '
        'optWorkbook
        '
        Me.optWorkbook.AutoSize = True
        Me.optWorkbook.Location = New System.Drawing.Point(19, 80)
        Me.optWorkbook.Name = "optWorkbook"
        Me.optWorkbook.Size = New System.Drawing.Size(121, 20)
        Me.optWorkbook.TabIndex = 2
        Me.optWorkbook.Text = "New Workbook"
        Me.optWorkbook.UseVisualStyleBackColor = True
        '
        'optWorksheet
        '
        Me.optWorksheet.AutoSize = True
        Me.optWorksheet.Checked = True
        Me.optWorksheet.Location = New System.Drawing.Point(19, 54)
        Me.optWorksheet.Name = "optWorksheet"
        Me.optWorksheet.Size = New System.Drawing.Size(123, 20)
        Me.optWorksheet.TabIndex = 1
        Me.optWorksheet.TabStop = True
        Me.optWorksheet.Text = "New Worksheet"
        Me.optWorksheet.UseVisualStyleBackColor = True
        '
        'optOutputRange
        '
        Me.optOutputRange.AutoSize = True
        Me.optOutputRange.Location = New System.Drawing.Point(20, 28)
        Me.optOutputRange.Name = "optOutputRange"
        Me.optOutputRange.Size = New System.Drawing.Size(110, 20)
        Me.optOutputRange.TabIndex = 0
        Me.optOutputRange.Text = "Output Range"
        Me.optOutputRange.UseVisualStyleBackColor = True
        '
        'grpInput
        '
        Me.grpInput.Controls.Add(Me.lblRefedit2)
        Me.grpInput.Controls.Add(Me.lblRefedit1)
        Me.grpInput.Controls.Add(Me.RefEdit1)
        Me.grpInput.Controls.Add(Me.RefEdit2)
        Me.grpInput.Controls.Add(Me.optByID)
        Me.grpInput.Controls.Add(Me.optByColumn)
        Me.grpInput.Location = New System.Drawing.Point(6, 6)
        Me.grpInput.Name = "grpInput"
        Me.grpInput.Size = New System.Drawing.Size(442, 158)
        Me.grpInput.TabIndex = 1
        Me.grpInput.TabStop = False
        Me.grpInput.Text = "Input"
        '
        'lblRefedit2
        '
        Me.lblRefedit2.Location = New System.Drawing.Point(6, 104)
        Me.lblRefedit2.Name = "lblRefedit2"
        Me.lblRefedit2.Size = New System.Drawing.Size(155, 51)
        Me.lblRefedit2.TabIndex = 3
        Me.lblRefedit2.Text = "Data:"
        '
        'lblRefedit1
        '
        Me.lblRefedit1.Location = New System.Drawing.Point(6, 60)
        Me.lblRefedit1.Name = "lblRefedit1"
        Me.lblRefedit1.Size = New System.Drawing.Size(155, 44)
        Me.lblRefedit1.TabIndex = 2
        Me.lblRefedit1.Text = "Group ID:"
        '
        'RefEdit1
        '
        Me.RefEdit1.Address = ""
        Me.RefEdit1.BackColor = System.Drawing.Color.Transparent
        Me.RefEdit1.ExcelConnector = Nothing
        Me.RefEdit1.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.RefEdit1.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.RefEdit1.Location = New System.Drawing.Point(159, 64)
        Me.RefEdit1.Margin = New System.Windows.Forms.Padding(4)
        Me.RefEdit1.Name = "RefEdit1"
        Me.RefEdit1.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.RefEdit1.Size = New System.Drawing.Size(283, 32)
        Me.RefEdit1.TabIndex = 4
        '
        'RefEdit2
        '
        Me.RefEdit2.Address = ""
        Me.RefEdit2.BackColor = System.Drawing.Color.Transparent
        Me.RefEdit2.ExcelConnector = Nothing
        Me.RefEdit2.ImageMaximized = Global.BESHStatNG.My.Resources.Resources.imgMaximized
        Me.RefEdit2.ImageMinimized = Global.BESHStatNG.My.Resources.Resources.imgMinimized
        Me.RefEdit2.Location = New System.Drawing.Point(159, 104)
        Me.RefEdit2.Margin = New System.Windows.Forms.Padding(4)
        Me.RefEdit2.Name = "RefEdit2"
        Me.RefEdit2.RefEditFont = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.RefEdit2.Size = New System.Drawing.Size(283, 32)
        Me.RefEdit2.TabIndex = 5
        '
        'optByID
        '
        Me.optByID.AutoSize = True
        Me.optByID.Checked = True
        Me.optByID.Location = New System.Drawing.Point(38, 37)
        Me.optByID.Name = "optByID"
        Me.optByID.Size = New System.Drawing.Size(99, 20)
        Me.optByID.TabIndex = 1
        Me.optByID.TabStop = True
        Me.optByID.Text = "Group by ID"
        Me.optByID.UseVisualStyleBackColor = True
        '
        'optByColumn
        '
        Me.optByColumn.AutoSize = True
        Me.optByColumn.Location = New System.Drawing.Point(192, 37)
        Me.optByColumn.Name = "optByColumn"
        Me.optByColumn.Size = New System.Drawing.Size(131, 20)
        Me.optByColumn.TabIndex = 0
        Me.optByColumn.Text = "Group by Column"
        Me.optByColumn.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsKruskalWallis
        '
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.lblKruskalWallisMethod)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.cmbKruskalWallisMethod)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.lblKruskalWallisAdjustment)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.cmbKruskalWallisAdjustment)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.lblKruskalWallisAdjustmentNote)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.lblKruskalWallisAlpha)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.btKruskalWallisReset)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.ckDescriptiveStatistics_KruskalWallis)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.ckBoxPlot_KruskalWallis)
        Me.TabPage_OptionsKruskalWallis.Controls.Add(Me.grpHomogeneity_KruskalWallis)
        Me.TabPage_OptionsKruskalWallis.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsKruskalWallis.Name = "TabPage_OptionsKruskalWallis"
        Me.TabPage_OptionsKruskalWallis.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsKruskalWallis.TabIndex = 14
        Me.TabPage_OptionsKruskalWallis.Text = "Options"
        Me.TabPage_OptionsKruskalWallis.UseVisualStyleBackColor = True
        '
        'lblKruskalWallisMethod
        '
        Me.lblKruskalWallisMethod.Location = New System.Drawing.Point(12, 12)
        Me.lblKruskalWallisMethod.Name = "lblKruskalWallisMethod"
        Me.lblKruskalWallisMethod.Size = New System.Drawing.Size(430, 20)
        Me.lblKruskalWallisMethod.TabIndex = 0
        Me.lblKruskalWallisMethod.Text = "Post hoc &method"
        '
        'cmbKruskalWallisMethod
        '
        Me.cmbKruskalWallisMethod.AccessibleName = "Post hoc method"
        Me.cmbKruskalWallisMethod.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbKruskalWallisMethod.FormattingEnabled = True
        Me.cmbKruskalWallisMethod.Items.AddRange(New Object() {"None", "Dunn", "Conover–Iman", "Dwass–Steel–Critchlow–Fligner (DSCF)"})
        Me.cmbKruskalWallisMethod.Location = New System.Drawing.Point(12, 34)
        Me.cmbKruskalWallisMethod.Name = "cmbKruskalWallisMethod"
        Me.cmbKruskalWallisMethod.Size = New System.Drawing.Size(430, 24)
        Me.cmbKruskalWallisMethod.TabIndex = 1
        '
        'lblKruskalWallisAdjustment
        '
        Me.lblKruskalWallisAdjustment.Location = New System.Drawing.Point(12, 70)
        Me.lblKruskalWallisAdjustment.Name = "lblKruskalWallisAdjustment"
        Me.lblKruskalWallisAdjustment.Size = New System.Drawing.Size(430, 20)
        Me.lblKruskalWallisAdjustment.TabIndex = 2
        Me.lblKruskalWallisAdjustment.Text = "P-value &adjustment"
        '
        'cmbKruskalWallisAdjustment
        '
        Me.cmbKruskalWallisAdjustment.AccessibleName = "P-value adjustment"
        Me.cmbKruskalWallisAdjustment.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbKruskalWallisAdjustment.FormattingEnabled = True
        Me.cmbKruskalWallisAdjustment.Items.AddRange(New Object() {"Holm", "Bonferroni"})
        Me.cmbKruskalWallisAdjustment.Location = New System.Drawing.Point(12, 92)
        Me.cmbKruskalWallisAdjustment.Name = "cmbKruskalWallisAdjustment"
        Me.cmbKruskalWallisAdjustment.Size = New System.Drawing.Size(170, 24)
        Me.cmbKruskalWallisAdjustment.TabIndex = 3
        '
        'lblKruskalWallisAdjustmentNote
        '
        Me.lblKruskalWallisAdjustmentNote.Location = New System.Drawing.Point(193, 94)
        Me.lblKruskalWallisAdjustmentNote.Name = "lblKruskalWallisAdjustmentNote"
        Me.lblKruskalWallisAdjustmentNote.Size = New System.Drawing.Size(249, 21)
        Me.lblKruskalWallisAdjustmentNote.TabIndex = 4
        Me.lblKruskalWallisAdjustmentNote.Text = "Holm is recommended."
        '
        'lblKruskalWallisAlpha
        '
        Me.lblKruskalWallisAlpha.Location = New System.Drawing.Point(12, 128)
        Me.lblKruskalWallisAlpha.Name = "lblKruskalWallisAlpha"
        Me.lblKruskalWallisAlpha.Size = New System.Drawing.Size(246, 20)
        Me.lblKruskalWallisAlpha.TabIndex = 5
        Me.lblKruskalWallisAlpha.Text = "Effective alpha"
        '
        'btKruskalWallisReset
        '
        Me.btKruskalWallisReset.AccessibleName = "Reset post hoc options"
        Me.btKruskalWallisReset.Location = New System.Drawing.Point(265, 126)
        Me.btKruskalWallisReset.Name = "btKruskalWallisReset"
        Me.btKruskalWallisReset.Size = New System.Drawing.Size(177, 24)
        Me.btKruskalWallisReset.TabIndex = 6
        Me.btKruskalWallisReset.Text = "&Reset post hoc options"
        Me.btKruskalWallisReset.UseVisualStyleBackColor = True
        '
        'ckDescriptiveStatistics_KruskalWallis
        '
        Me.ckDescriptiveStatistics_KruskalWallis.AccessibleName = "Full descriptive statistics"
        Me.ckDescriptiveStatistics_KruskalWallis.Checked = True
        Me.ckDescriptiveStatistics_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptiveStatistics_KruskalWallis.Location = New System.Drawing.Point(12, 162)
        Me.ckDescriptiveStatistics_KruskalWallis.Name = "ckDescriptiveStatistics_KruskalWallis"
        Me.ckDescriptiveStatistics_KruskalWallis.Size = New System.Drawing.Size(430, 22)
        Me.ckDescriptiveStatistics_KruskalWallis.TabIndex = 7
        Me.ckDescriptiveStatistics_KruskalWallis.Text = "Full Descriptive Statistics"
        Me.ckDescriptiveStatistics_KruskalWallis.UseVisualStyleBackColor = True
        '
        'ckBoxPlot_KruskalWallis
        '
        Me.ckBoxPlot_KruskalWallis.AccessibleName = "Box and whiskers plot"
        Me.ckBoxPlot_KruskalWallis.Checked = True
        Me.ckBoxPlot_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_KruskalWallis.Location = New System.Drawing.Point(12, 188)
        Me.ckBoxPlot_KruskalWallis.Name = "ckBoxPlot_KruskalWallis"
        Me.ckBoxPlot_KruskalWallis.Size = New System.Drawing.Size(430, 22)
        Me.ckBoxPlot_KruskalWallis.TabIndex = 8
        Me.ckBoxPlot_KruskalWallis.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot_KruskalWallis.UseVisualStyleBackColor = True
        '
        'grpHomogeneity_KruskalWallis
        '
        Me.grpHomogeneity_KruskalWallis.Controls.Add(Me.ckFlignerKilleen_KruskalWallis)
        Me.grpHomogeneity_KruskalWallis.Controls.Add(Me.ckSquaredRanks_KruskalWallis)
        Me.grpHomogeneity_KruskalWallis.Controls.Add(Me.ckLevene_KruskalWallis)
        Me.grpHomogeneity_KruskalWallis.Controls.Add(Me.ckBartlett_KruskalWallis)
        Me.grpHomogeneity_KruskalWallis.Location = New System.Drawing.Point(12, 220)
        Me.grpHomogeneity_KruskalWallis.Name = "grpHomogeneity_KruskalWallis"
        Me.grpHomogeneity_KruskalWallis.Size = New System.Drawing.Size(430, 91)
        Me.grpHomogeneity_KruskalWallis.TabIndex = 9
        Me.grpHomogeneity_KruskalWallis.TabStop = False
        Me.grpHomogeneity_KruskalWallis.Text = "Homogeneity of Variances"
        '
        'ckFlignerKilleen_KruskalWallis
        '
        Me.ckFlignerKilleen_KruskalWallis.AccessibleName = "Fligner-Killeen test"
        Me.ckFlignerKilleen_KruskalWallis.Checked = True
        Me.ckFlignerKilleen_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckFlignerKilleen_KruskalWallis.Location = New System.Drawing.Point(12, 25)
        Me.ckFlignerKilleen_KruskalWallis.Name = "ckFlignerKilleen_KruskalWallis"
        Me.ckFlignerKilleen_KruskalWallis.Size = New System.Drawing.Size(192, 22)
        Me.ckFlignerKilleen_KruskalWallis.TabIndex = 0
        Me.ckFlignerKilleen_KruskalWallis.Text = "Fligner-Killeen Test"
        Me.ckFlignerKilleen_KruskalWallis.UseVisualStyleBackColor = True
        '
        'ckSquaredRanks_KruskalWallis
        '
        Me.ckSquaredRanks_KruskalWallis.AccessibleName = "Squared ranks test"
        Me.ckSquaredRanks_KruskalWallis.Checked = True
        Me.ckSquaredRanks_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSquaredRanks_KruskalWallis.Location = New System.Drawing.Point(213, 25)
        Me.ckSquaredRanks_KruskalWallis.Name = "ckSquaredRanks_KruskalWallis"
        Me.ckSquaredRanks_KruskalWallis.Size = New System.Drawing.Size(192, 22)
        Me.ckSquaredRanks_KruskalWallis.TabIndex = 1
        Me.ckSquaredRanks_KruskalWallis.Text = "Squared Ranks"
        Me.ckSquaredRanks_KruskalWallis.UseVisualStyleBackColor = True
        '
        'ckLevene_KruskalWallis
        '
        Me.ckLevene_KruskalWallis.AccessibleName = "Levene's test"
        Me.ckLevene_KruskalWallis.Checked = True
        Me.ckLevene_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckLevene_KruskalWallis.Location = New System.Drawing.Point(12, 56)
        Me.ckLevene_KruskalWallis.Name = "ckLevene_KruskalWallis"
        Me.ckLevene_KruskalWallis.Size = New System.Drawing.Size(192, 22)
        Me.ckLevene_KruskalWallis.TabIndex = 2
        Me.ckLevene_KruskalWallis.Text = "Levene's Test"
        Me.ckLevene_KruskalWallis.UseVisualStyleBackColor = True
        '
        'ckBartlett_KruskalWallis
        '
        Me.ckBartlett_KruskalWallis.AccessibleName = "Bartlett's test"
        Me.ckBartlett_KruskalWallis.Checked = True
        Me.ckBartlett_KruskalWallis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBartlett_KruskalWallis.Location = New System.Drawing.Point(213, 56)
        Me.ckBartlett_KruskalWallis.Name = "ckBartlett_KruskalWallis"
        Me.ckBartlett_KruskalWallis.Size = New System.Drawing.Size(192, 22)
        Me.ckBartlett_KruskalWallis.TabIndex = 3
        Me.ckBartlett_KruskalWallis.Text = "Bartlett's Test"
        Me.ckBartlett_KruskalWallis.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsNormality
        '
        Me.TabPage_OptionsNormality.Controls.Add(Me.ckDescriptiveStatistics_Normality)
        Me.TabPage_OptionsNormality.Controls.Add(Me.ckBoxPlot_Normality)
        Me.TabPage_OptionsNormality.Controls.Add(Me.grpKolmogorovSmirnov)
        Me.TabPage_OptionsNormality.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsNormality.Name = "TabPage_OptionsNormality"
        Me.TabPage_OptionsNormality.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsNormality.TabIndex = 13
        Me.TabPage_OptionsNormality.Text = "Options"
        Me.TabPage_OptionsNormality.UseVisualStyleBackColor = True
        '
        'ckDescriptiveStatistics_Normality
        '
        Me.ckDescriptiveStatistics_Normality.AutoSize = True
        Me.ckDescriptiveStatistics_Normality.Checked = True
        Me.ckDescriptiveStatistics_Normality.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptiveStatistics_Normality.Location = New System.Drawing.Point(12, 12)
        Me.ckDescriptiveStatistics_Normality.Name = "ckDescriptiveStatistics_Normality"
        Me.ckDescriptiveStatistics_Normality.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptiveStatistics_Normality.TabIndex = 0
        Me.ckDescriptiveStatistics_Normality.Text = "Full Descriptive Statistics"
        Me.ckDescriptiveStatistics_Normality.UseVisualStyleBackColor = True
        '
        'ckBoxPlot_Normality
        '
        Me.ckBoxPlot_Normality.AutoSize = True
        Me.ckBoxPlot_Normality.Checked = True
        Me.ckBoxPlot_Normality.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_Normality.Location = New System.Drawing.Point(12, 42)
        Me.ckBoxPlot_Normality.Name = "ckBoxPlot_Normality"
        Me.ckBoxPlot_Normality.Size = New System.Drawing.Size(163, 20)
        Me.ckBoxPlot_Normality.TabIndex = 1
        Me.ckBoxPlot_Normality.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot_Normality.UseVisualStyleBackColor = True
        '
        'grpKolmogorovSmirnov
        '
        Me.grpKolmogorovSmirnov.Location = New System.Drawing.Point(12, 78)
        Me.grpKolmogorovSmirnov.Size = New System.Drawing.Size(430, 210)
        Me.grpKolmogorovSmirnov.Name = "grpKolmogorovSmirnov"
        Me.grpKolmogorovSmirnov.Text = "One-sample Kolmogorov-Smirnov"
        Me.grpKolmogorovSmirnov.TabIndex = 2
        Me.ckKolmogorovSmirnov.AutoSize = True
        Me.ckKolmogorovSmirnov.Location = New System.Drawing.Point(12, 20)
        Me.ckKolmogorovSmirnov.Name = "ckKolmogorovSmirnov"
        Me.ckKolmogorovSmirnov.Text = "Include KS test (automatic ECDF/CDF chart)"
        Me.ckKolmogorovSmirnov.Checked = False
        Me.ckKolmogorovSmirnov.TabIndex = 0
        Me.cmbKsNullMode.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbKsNullMode.Location = New System.Drawing.Point(12, 50)
        Me.cmbKsNullMode.Size = New System.Drawing.Size(405, 24)
        Me.cmbKsNullMode.Name = "cmbKsNullMode"
        Me.cmbKsNullMode.AccessibleName = "Normal reference"
        Me.cmbKsNullMode.TabIndex = 1
        Me.cmbKsNullMode.Items.AddRange(New Object() {"Normality: mean and SD estimated; Monte Carlo", "Goodness-of-fit: fixed normal mean and SD"})
        Me.cmbKsNullMode.SelectedIndex = 0
        Me.cmbKsNullMode.Enabled = False
        Me.lblKsMean.Location = New System.Drawing.Point(12, 90)
        Me.lblKsMean.Size = New System.Drawing.Size(57, 20)
        Me.lblKsMean.Text = "Mean"
        Me.lblKsMean.Name = "lblKsMean"
        Me.txtKsMean.Location = New System.Drawing.Point(76, 86)
        Me.txtKsMean.Size = New System.Drawing.Size(85, 22)
        Me.txtKsMean.Name = "txtKsMean"
        Me.txtKsMean.AccessibleName = "Fixed normal mean"
        Me.txtKsMean.TabIndex = 2
        Me.txtKsMean.Text = "0"
        Me.txtKsMean.Enabled = False
        Me.lblKsStandardDeviation.Location = New System.Drawing.Point(175, 90)
        Me.lblKsStandardDeviation.Size = New System.Drawing.Size(40, 20)
        Me.lblKsStandardDeviation.Text = "SD"
        Me.lblKsStandardDeviation.Name = "lblKsStandardDeviation"
        Me.txtKsStandardDeviation.Location = New System.Drawing.Point(224, 86)
        Me.txtKsStandardDeviation.Size = New System.Drawing.Size(85, 22)
        Me.txtKsStandardDeviation.Name = "txtKsStandardDeviation"
        Me.txtKsStandardDeviation.AccessibleName = "Fixed normal standard deviation"
        Me.txtKsStandardDeviation.TabIndex = 3
        Me.txtKsStandardDeviation.Text = "1"
        Me.txtKsStandardDeviation.Enabled = False
        Me.lblKsReplicates.Location = New System.Drawing.Point(12, 126)
        Me.lblKsReplicates.Size = New System.Drawing.Size(128, 20)
        Me.lblKsReplicates.Text = "MC replicates B"
        Me.lblKsReplicates.Name = "lblKsReplicates"
        Me.cmbKsReplicates.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbKsReplicates.Location = New System.Drawing.Point(150, 122)
        Me.cmbKsReplicates.Size = New System.Drawing.Size(175, 24)
        Me.cmbKsReplicates.Name = "cmbKsReplicates"
        Me.cmbKsReplicates.AccessibleName = "Monte Carlo replicates"
        Me.cmbKsReplicates.TabIndex = 4
        Me.cmbKsReplicates.Items.AddRange(New Object() {"1999 (faster preset)", "9999 (default)"})
        Me.cmbKsReplicates.SelectedIndex = 1
        Me.cmbKsReplicates.Enabled = False
        Me.lblKsAlpha.Location = New System.Drawing.Point(12, 164)
        Me.lblKsAlpha.Size = New System.Drawing.Size(390, 28)
        Me.lblKsAlpha.Name = "lblKsAlpha"
        Me.lblKsAlpha.Text = "Effective alpha: global default"
        Me.grpKolmogorovSmirnov.Controls.Add(Me.ckKolmogorovSmirnov)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.cmbKsNullMode)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.txtKsMean)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.txtKsStandardDeviation)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.cmbKsReplicates)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.lblKsMean)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.lblKsStandardDeviation)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.lblKsReplicates)
        Me.grpKolmogorovSmirnov.Controls.Add(Me.lblKsAlpha)
        '
        'TabPage_Options
        '
        Me.TabPage_Options.Controls.Add(Me.lblAlpha)
        Me.TabPage_Options.Controls.Add(Me.spinBtnAlpha)
        Me.TabPage_Options.Controls.Add(Me.grpHomogeneityVariances)
        Me.TabPage_Options.Controls.Add(Me.ckWelch)
        Me.TabPage_Options.Controls.Add(Me.grpANOVA1MCP)
        Me.TabPage_Options.Controls.Add(Me.ckBoxPlot)
        Me.TabPage_Options.Controls.Add(Me.ckDescriptiveStatistics)
        Me.TabPage_Options.Controls.Add(Me.ckEstimateOfShift)
        Me.TabPage_Options.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_Options.Name = "TabPage_Options"
        Me.TabPage_Options.Padding = New System.Windows.Forms.Padding(3)
        Me.TabPage_Options.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_Options.TabIndex = 1
        Me.TabPage_Options.Text = "Options"
        Me.TabPage_Options.UseVisualStyleBackColor = True
        '
        'lblAlpha
        '
        Me.lblAlpha.AutoSize = True
        Me.lblAlpha.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblAlpha.Location = New System.Drawing.Point(210, 49)
        Me.lblAlpha.Name = "lblAlpha"
        Me.lblAlpha.Size = New System.Drawing.Size(41, 16)
        Me.lblAlpha.TabIndex = 7
        Me.lblAlpha.Text = "alpha"
        Me.lblAlpha.Visible = False
        '
        'spinBtnAlpha
        '
        Me.spinBtnAlpha.DecimalPlaces = 3
        Me.spinBtnAlpha.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.spinBtnAlpha.Increment = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlpha.Location = New System.Drawing.Point(258, 47)
        Me.spinBtnAlpha.Maximum = New Decimal(New Integer() {999, 0, 0, 196608})
        Me.spinBtnAlpha.Minimum = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlpha.Name = "spinBtnAlpha"
        Me.spinBtnAlpha.Size = New System.Drawing.Size(67, 22)
        Me.spinBtnAlpha.TabIndex = 6
        Me.spinBtnAlpha.Value = New Decimal(New Integer() {5, 0, 0, 131072})
        Me.spinBtnAlpha.Visible = False
        '
        'grpHomogeneityVariances
        '
        Me.grpHomogeneityVariances.Controls.Add(Me.ckCochranC)
        Me.grpHomogeneityVariances.Controls.Add(Me.ckLevene)
        Me.grpHomogeneityVariances.Controls.Add(Me.ckBartlett)
        Me.grpHomogeneityVariances.Controls.Add(Me.ckSquaredRanks)
        Me.grpHomogeneityVariances.Controls.Add(Me.ckFlignerKilleen)
        Me.grpHomogeneityVariances.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpHomogeneityVariances.Location = New System.Drawing.Point(5, 75)
        Me.grpHomogeneityVariances.Name = "grpHomogeneityVariances"
        Me.grpHomogeneityVariances.Size = New System.Drawing.Size(447, 81)
        Me.grpHomogeneityVariances.TabIndex = 5
        Me.grpHomogeneityVariances.TabStop = False
        Me.grpHomogeneityVariances.Text = "Homogeneity of Variances"
        Me.grpHomogeneityVariances.Visible = False
        '
        'ckCochranC
        Me.ckCochranC.AutoSize = True
        Me.ckCochranC.Checked = False
        Me.ckCochranC.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCochranC.Location = New System.Drawing.Point(306, 27)
        Me.ckCochranC.Name = "ckCochranC"
        Me.ckCochranC.Size = New System.Drawing.Size(132, 36)
        Me.ckCochranC.TabIndex = 4
        Me.ckCochranC.Text = "Cochran C" & Global.Microsoft.VisualBasic.ChrW(10) & "variance outlier"
        Me.ckCochranC.UseVisualStyleBackColor = True
        Me.ckCochranC.Visible = False
        'ckLevene
        '
        Me.ckLevene.AutoSize = True
        Me.ckLevene.Checked = True
        Me.ckLevene.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckLevene.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckLevene.Location = New System.Drawing.Point(13, 53)
        Me.ckLevene.Name = "ckLevene"
        Me.ckLevene.Size = New System.Drawing.Size(114, 20)
        Me.ckLevene.TabIndex = 3
        Me.ckLevene.Text = "Levene's Test"
        Me.ckLevene.UseVisualStyleBackColor = True
        '
        'ckBartlett
        '
        Me.ckBartlett.AutoSize = True
        Me.ckBartlett.Checked = True
        Me.ckBartlett.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBartlett.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckBartlett.Location = New System.Drawing.Point(166, 53)
        Me.ckBartlett.Name = "ckBartlett"
        Me.ckBartlett.Size = New System.Drawing.Size(110, 20)
        Me.ckBartlett.TabIndex = 2
        Me.ckBartlett.Text = "Bartlett's Test"
        Me.ckBartlett.UseVisualStyleBackColor = True
        '
        'ckSquaredRanks
        '
        Me.ckSquaredRanks.AutoSize = True
        Me.ckSquaredRanks.Checked = True
        Me.ckSquaredRanks.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSquaredRanks.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckSquaredRanks.Location = New System.Drawing.Point(166, 27)
        Me.ckSquaredRanks.Name = "ckSquaredRanks"
        Me.ckSquaredRanks.Size = New System.Drawing.Size(123, 20)
        Me.ckSquaredRanks.TabIndex = 1
        Me.ckSquaredRanks.Text = "Squared Ranks"
        Me.ckSquaredRanks.UseVisualStyleBackColor = True
        '
        'ckFlignerKilleen
        '
        Me.ckFlignerKilleen.AutoSize = True
        Me.ckFlignerKilleen.Checked = True
        Me.ckFlignerKilleen.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckFlignerKilleen.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckFlignerKilleen.Location = New System.Drawing.Point(13, 27)
        Me.ckFlignerKilleen.Name = "ckFlignerKilleen"
        Me.ckFlignerKilleen.Size = New System.Drawing.Size(144, 20)
        Me.ckFlignerKilleen.TabIndex = 0
        Me.ckFlignerKilleen.Text = "Fligner-Killeen Test"
        Me.ckFlignerKilleen.UseVisualStyleBackColor = True
        '
        'ckWelch
        '
        Me.ckWelch.AutoSize = True
        Me.ckWelch.Checked = True
        Me.ckWelch.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckWelch.Location = New System.Drawing.Point(17, 161)
        Me.ckWelch.Name = "ckWelch"
        Me.ckWelch.Size = New System.Drawing.Size(157, 20)
        Me.ckWelch.TabIndex = 4
        Me.ckWelch.Text = "Perform Welch's Test"
        Me.ckWelch.UseVisualStyleBackColor = True
        Me.ckWelch.Visible = False
        '
        'grpANOVA1MCP
        '
        Me.grpANOVA1MCP.Controls.Add(Me.ckHsuMcb)
        Me.grpANOVA1MCP.Controls.Add(Me.cmbHsuMcbBest)
        Me.grpANOVA1MCP.Controls.Add(Me.btDunnettChoices)
        Me.grpANOVA1MCP.Controls.Add(Me.cmbDunnettControl)
        Me.grpANOVA1MCP.Controls.Add(Me.ckDunnett)
        Me.grpANOVA1MCP.Controls.Add(Me.ckGamesHowell)
        Me.grpANOVA1MCP.Controls.Add(Me.ckBonferroni)
        Me.grpANOVA1MCP.Controls.Add(Me.ckLSD)
        Me.grpANOVA1MCP.Controls.Add(Me.ckTukey)
        Me.grpANOVA1MCP.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpANOVA1MCP.Location = New System.Drawing.Point(5, 186)
        Me.grpANOVA1MCP.Name = "grpANOVA1MCP"
        Me.grpANOVA1MCP.Size = New System.Drawing.Size(447, 147)
        Me.grpANOVA1MCP.TabIndex = 3
        Me.grpANOVA1MCP.TabStop = False
        Me.grpANOVA1MCP.Text = "Multiple Comparisons"
        Me.grpANOVA1MCP.Visible = False
        '
        'ckGamesHowell
        '
        Me.ckGamesHowell.AutoSize = True
        Me.ckGamesHowell.Checked = True
        Me.ckGamesHowell.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckGamesHowell.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckGamesHowell.Location = New System.Drawing.Point(13, 53)
        Me.ckGamesHowell.Name = "ckGamesHowell"
        Me.ckGamesHowell.Size = New System.Drawing.Size(117, 20)
        Me.ckGamesHowell.TabIndex = 3
        Me.ckGamesHowell.Text = "Games Howell"
        Me.ckGamesHowell.UseVisualStyleBackColor = True
        '
        'ckBonferroni
        '
        Me.ckBonferroni.AutoSize = True
        Me.ckBonferroni.Checked = True
        Me.ckBonferroni.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBonferroni.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckBonferroni.Location = New System.Drawing.Point(308, 27)
        Me.ckBonferroni.Name = "ckBonferroni"
        Me.ckBonferroni.Size = New System.Drawing.Size(90, 20)
        Me.ckBonferroni.TabIndex = 2
        Me.ckBonferroni.Text = "Bonferroni"
        Me.ckBonferroni.UseVisualStyleBackColor = True
        '
        'ckLSD
        '
        Me.ckLSD.AutoSize = True
        Me.ckLSD.Checked = True
        Me.ckLSD.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckLSD.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckLSD.Location = New System.Drawing.Point(166, 27)
        Me.ckLSD.Name = "ckLSD"
        Me.ckLSD.Size = New System.Drawing.Size(55, 20)
        Me.ckLSD.TabIndex = 1
        Me.ckLSD.Text = "LSD"
        Me.ckLSD.UseVisualStyleBackColor = True
        '
        'ckTukey
        '
        Me.ckTukey.AutoSize = True
        Me.ckTukey.Checked = True
        Me.ckTukey.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckTukey.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckTukey.Location = New System.Drawing.Point(13, 27)
        Me.ckTukey.Name = "ckTukey"
        Me.ckTukey.Size = New System.Drawing.Size(114, 20)
        Me.ckTukey.TabIndex = 0
        Me.ckTukey.Text = "Tukey-Kramer"
        Me.ckTukey.UseVisualStyleBackColor = True
        '
        'ckBoxPlot
        '
        Me.ckBoxPlot.AutoSize = True
        Me.ckBoxPlot.Checked = True
        Me.ckBoxPlot.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot.Location = New System.Drawing.Point(17, 22)
        Me.ckBoxPlot.Name = "ckBoxPlot"
        Me.ckBoxPlot.Size = New System.Drawing.Size(163, 20)
        Me.ckBoxPlot.TabIndex = 2
        Me.ckBoxPlot.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot.UseVisualStyleBackColor = True
        Me.ckBoxPlot.Visible = False
        '
        'ckDescriptiveStatistics
        '
        Me.ckDescriptiveStatistics.AutoSize = True
        Me.ckDescriptiveStatistics.Checked = True
        Me.ckDescriptiveStatistics.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptiveStatistics.Location = New System.Drawing.Point(17, 48)
        Me.ckDescriptiveStatistics.Name = "ckDescriptiveStatistics"
        Me.ckDescriptiveStatistics.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptiveStatistics.TabIndex = 1
        Me.ckDescriptiveStatistics.Text = "Full Descriptive Statistics"
        Me.ckDescriptiveStatistics.UseVisualStyleBackColor = True
        Me.ckDescriptiveStatistics.Visible = False
        '
        'ckEstimateOfShift
        '
        Me.ckEstimateOfShift.AutoSize = True
        Me.ckEstimateOfShift.Checked = True
        Me.ckEstimateOfShift.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckEstimateOfShift.Location = New System.Drawing.Point(213, 22)
        Me.ckEstimateOfShift.Name = "ckEstimateOfShift"
        Me.ckEstimateOfShift.Size = New System.Drawing.Size(227, 20)
        Me.ckEstimateOfShift.TabIndex = 0
        Me.ckEstimateOfShift.Text = "Hodges-Lehman Estimate of Shift"
        Me.ckEstimateOfShift.UseVisualStyleBackColor = True
        Me.ckEstimateOfShift.Visible = False
        '
        'TabPage_OptionsDescriptive
        '
        Me.TabPage_OptionsDescriptive.Controls.Add(Me.grpDescriptiveStat)
        Me.TabPage_OptionsDescriptive.Controls.Add(Me.ckBoxPlot_Descriptive)
        Me.TabPage_OptionsDescriptive.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsDescriptive.Name = "TabPage_OptionsDescriptive"
        Me.TabPage_OptionsDescriptive.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsDescriptive.TabIndex = 2
        Me.TabPage_OptionsDescriptive.Text = "Options"
        Me.TabPage_OptionsDescriptive.UseVisualStyleBackColor = True
        '
        'grpDescriptiveStat
        '
        Me.grpDescriptiveStat.Controls.Add(Me.ckRange)
        Me.grpDescriptiveStat.Controls.Add(Me.ckMax)
        Me.grpDescriptiveStat.Controls.Add(Me.ckMin)
        Me.grpDescriptiveStat.Controls.Add(Me.ckIQR)
        Me.grpDescriptiveStat.Controls.Add(Me.ckQ3)
        Me.grpDescriptiveStat.Controls.Add(Me.ckQ1)
        Me.grpDescriptiveStat.Controls.Add(Me.ckKurtosis)
        Me.grpDescriptiveStat.Controls.Add(Me.ckSkewness)
        Me.grpDescriptiveStat.Controls.Add(Me.ckSEM)
        Me.grpDescriptiveStat.Controls.Add(Me.ckSD)
        Me.grpDescriptiveStat.Controls.Add(Me.ckShapiroWilk)
        Me.grpDescriptiveStat.Controls.Add(Me.ckVariance)
        Me.grpDescriptiveStat.Controls.Add(Me.ckCV)
        Me.grpDescriptiveStat.Controls.Add(Me.ckMedian)
        Me.grpDescriptiveStat.Controls.Add(Me.ckMean)
        Me.grpDescriptiveStat.Controls.Add(Me.ckN)
        Me.grpDescriptiveStat.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpDescriptiveStat.Location = New System.Drawing.Point(10, 43)
        Me.grpDescriptiveStat.Name = "grpDescriptiveStat"
        Me.grpDescriptiveStat.Size = New System.Drawing.Size(425, 203)
        Me.grpDescriptiveStat.TabIndex = 4
        Me.grpDescriptiveStat.TabStop = False
        Me.grpDescriptiveStat.Text = "Statistics"
        '
        'ckRange
        '
        Me.ckRange.AutoSize = True
        Me.ckRange.Checked = True
        Me.ckRange.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckRange.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckRange.Location = New System.Drawing.Point(299, 131)
        Me.ckRange.Name = "ckRange"
        Me.ckRange.Size = New System.Drawing.Size(70, 20)
        Me.ckRange.TabIndex = 15
        Me.ckRange.Text = "Range"
        Me.ckRange.UseVisualStyleBackColor = True
        '
        'ckMax
        '
        Me.ckMax.AutoSize = True
        Me.ckMax.Checked = True
        Me.ckMax.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckMax.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckMax.Location = New System.Drawing.Point(299, 105)
        Me.ckMax.Name = "ckMax"
        Me.ckMax.Size = New System.Drawing.Size(86, 20)
        Me.ckMax.TabIndex = 14
        Me.ckMax.Text = "Maximum"
        Me.ckMax.UseVisualStyleBackColor = True
        '
        'ckMin
        '
        Me.ckMin.AutoSize = True
        Me.ckMin.Checked = True
        Me.ckMin.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckMin.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckMin.Location = New System.Drawing.Point(299, 79)
        Me.ckMin.Name = "ckMin"
        Me.ckMin.Size = New System.Drawing.Size(82, 20)
        Me.ckMin.TabIndex = 13
        Me.ckMin.Text = "Minimum"
        Me.ckMin.UseVisualStyleBackColor = True
        '
        'ckIQR
        '
        Me.ckIQR.AutoSize = True
        Me.ckIQR.Checked = True
        Me.ckIQR.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckIQR.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckIQR.Location = New System.Drawing.Point(299, 53)
        Me.ckIQR.Name = "ckIQR"
        Me.ckIQR.Size = New System.Drawing.Size(52, 20)
        Me.ckIQR.TabIndex = 12
        Me.ckIQR.Text = "IQR"
        Me.ckIQR.UseVisualStyleBackColor = True
        '
        'ckQ3
        '
        Me.ckQ3.AutoSize = True
        Me.ckQ3.Checked = True
        Me.ckQ3.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckQ3.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckQ3.Location = New System.Drawing.Point(299, 27)
        Me.ckQ3.Name = "ckQ3"
        Me.ckQ3.Size = New System.Drawing.Size(46, 20)
        Me.ckQ3.TabIndex = 11
        Me.ckQ3.Text = "Q3"
        Me.ckQ3.UseVisualStyleBackColor = True
        '
        'ckQ1
        '
        Me.ckQ1.AutoSize = True
        Me.ckQ1.Checked = True
        Me.ckQ1.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckQ1.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckQ1.Location = New System.Drawing.Point(180, 131)
        Me.ckQ1.Name = "ckQ1"
        Me.ckQ1.Size = New System.Drawing.Size(46, 20)
        Me.ckQ1.TabIndex = 10
        Me.ckQ1.Text = "Q1"
        Me.ckQ1.UseVisualStyleBackColor = True
        '
        'ckKurtosis
        '
        Me.ckKurtosis.AutoSize = True
        Me.ckKurtosis.Checked = True
        Me.ckKurtosis.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckKurtosis.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckKurtosis.Location = New System.Drawing.Point(180, 105)
        Me.ckKurtosis.Name = "ckKurtosis"
        Me.ckKurtosis.Size = New System.Drawing.Size(76, 20)
        Me.ckKurtosis.TabIndex = 9
        Me.ckKurtosis.Text = "Kurtosis"
        Me.ckKurtosis.UseVisualStyleBackColor = True
        '
        'ckSkewness
        '
        Me.ckSkewness.AutoSize = True
        Me.ckSkewness.Checked = True
        Me.ckSkewness.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSkewness.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckSkewness.Location = New System.Drawing.Point(180, 79)
        Me.ckSkewness.Name = "ckSkewness"
        Me.ckSkewness.Size = New System.Drawing.Size(91, 20)
        Me.ckSkewness.TabIndex = 8
        Me.ckSkewness.Text = "Skewness"
        Me.ckSkewness.UseVisualStyleBackColor = True
        '
        'ckSEM
        '
        Me.ckSEM.AutoSize = True
        Me.ckSEM.Checked = True
        Me.ckSEM.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSEM.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckSEM.Location = New System.Drawing.Point(180, 53)
        Me.ckSEM.Name = "ckSEM"
        Me.ckSEM.Size = New System.Drawing.Size(58, 20)
        Me.ckSEM.TabIndex = 7
        Me.ckSEM.Text = "SEM"
        Me.ckSEM.UseVisualStyleBackColor = True
        '
        'ckSD
        '
        Me.ckSD.AutoSize = True
        Me.ckSD.Checked = True
        Me.ckSD.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSD.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckSD.Location = New System.Drawing.Point(180, 27)
        Me.ckSD.Name = "ckSD"
        Me.ckSD.Size = New System.Drawing.Size(48, 20)
        Me.ckSD.TabIndex = 6
        Me.ckSD.Text = "SD"
        Me.ckSD.UseVisualStyleBackColor = True
        '
        'ckShapiroWilk
        '
        Me.ckShapiroWilk.AutoSize = True
        Me.ckShapiroWilk.Checked = True
        Me.ckShapiroWilk.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckShapiroWilk.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckShapiroWilk.Location = New System.Drawing.Point(13, 169)
        Me.ckShapiroWilk.Name = "ckShapiroWilk"
        Me.ckShapiroWilk.Size = New System.Drawing.Size(136, 20)
        Me.ckShapiroWilk.TabIndex = 5
        Me.ckShapiroWilk.Text = "Shapiro-Wilk Test"
        Me.ckShapiroWilk.UseVisualStyleBackColor = True
        '
        'ckVariance
        '
        Me.ckVariance.AutoSize = True
        Me.ckVariance.Checked = True
        Me.ckVariance.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckVariance.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckVariance.Location = New System.Drawing.Point(13, 131)
        Me.ckVariance.Name = "ckVariance"
        Me.ckVariance.Size = New System.Drawing.Size(83, 20)
        Me.ckVariance.TabIndex = 4
        Me.ckVariance.Text = "Variance"
        Me.ckVariance.UseVisualStyleBackColor = True
        '
        'ckCV
        '
        Me.ckCV.AutoSize = True
        Me.ckCV.Checked = True
        Me.ckCV.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCV.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCV.Location = New System.Drawing.Point(13, 105)
        Me.ckCV.Name = "ckCV"
        Me.ckCV.Size = New System.Drawing.Size(161, 20)
        Me.ckCV.TabIndex = 3
        Me.ckCV.Text = "Coefficient of Variation"
        Me.ckCV.UseVisualStyleBackColor = True
        '
        'ckMedian
        '
        Me.ckMedian.AutoSize = True
        Me.ckMedian.Checked = True
        Me.ckMedian.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckMedian.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckMedian.Location = New System.Drawing.Point(13, 79)
        Me.ckMedian.Name = "ckMedian"
        Me.ckMedian.Size = New System.Drawing.Size(74, 20)
        Me.ckMedian.TabIndex = 2
        Me.ckMedian.Text = "Median"
        Me.ckMedian.UseVisualStyleBackColor = True
        '
        'ckMean
        '
        Me.ckMean.AutoSize = True
        Me.ckMean.Checked = True
        Me.ckMean.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckMean.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckMean.Location = New System.Drawing.Point(13, 53)
        Me.ckMean.Name = "ckMean"
        Me.ckMean.Size = New System.Drawing.Size(63, 20)
        Me.ckMean.TabIndex = 1
        Me.ckMean.Text = "Mean"
        Me.ckMean.UseVisualStyleBackColor = True
        '
        'ckN
        '
        Me.ckN.AutoSize = True
        Me.ckN.Checked = True
        Me.ckN.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckN.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckN.Location = New System.Drawing.Point(13, 27)
        Me.ckN.Name = "ckN"
        Me.ckN.Size = New System.Drawing.Size(109, 20)
        Me.ckN.TabIndex = 0
        Me.ckN.Text = "N (valid data)"
        Me.ckN.UseVisualStyleBackColor = True
        '
        'ckBoxPlot_Descriptive
        '
        Me.ckBoxPlot_Descriptive.AutoSize = True
        Me.ckBoxPlot_Descriptive.Checked = True
        Me.ckBoxPlot_Descriptive.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_Descriptive.Location = New System.Drawing.Point(21, 17)
        Me.ckBoxPlot_Descriptive.Name = "ckBoxPlot_Descriptive"
        Me.ckBoxPlot_Descriptive.Size = New System.Drawing.Size(163, 20)
        Me.ckBoxPlot_Descriptive.TabIndex = 3
        Me.ckBoxPlot_Descriptive.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot_Descriptive.UseVisualStyleBackColor = True
        Me.ckBoxPlot_Descriptive.Visible = False
        '
        'TabPage_OptionsHistogram
        '
        Me.TabPage_OptionsHistogram.Controls.Add(Me.ckBoxPlot_Histogram)
        Me.TabPage_OptionsHistogram.Controls.Add(Me.ckHistogramPrettyBreaks)
        Me.TabPage_OptionsHistogram.Controls.Add(Me.ckOverlay)
        Me.TabPage_OptionsHistogram.Controls.Add(Me.grpBinSize)
        Me.TabPage_OptionsHistogram.Controls.Add(Me.ckDescriptive_Histogram)
        Me.TabPage_OptionsHistogram.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsHistogram.Name = "TabPage_OptionsHistogram"
        Me.TabPage_OptionsHistogram.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsHistogram.TabIndex = 3
        Me.TabPage_OptionsHistogram.Text = "Options"
        Me.TabPage_OptionsHistogram.UseVisualStyleBackColor = True
        '
        'ckHistogramPrettyBreaks
        '
        Me.ckHistogramPrettyBreaks.AutoSize = True
        Me.ckHistogramPrettyBreaks.Checked = True
        Me.ckHistogramPrettyBreaks.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckHistogramPrettyBreaks.Location = New System.Drawing.Point(22, 270)
        Me.ckHistogramPrettyBreaks.Name = "ckHistogramPrettyBreaks"
        Me.ckHistogramPrettyBreaks.Size = New System.Drawing.Size(173, 20)
        Me.ckHistogramPrettyBreaks.TabIndex = 12
        Me.ckHistogramPrettyBreaks.Text = "Pretty bin boundaries"
        Me.ckHistogramPrettyBreaks.AccessibleDescription = "On preserves rounded pretty boundaries. Off uses unsnapped rule-derived bin boundaries. See Help for widths, fallback and interval conventions."
        Me.ckHistogramPrettyBreaks.UseVisualStyleBackColor = True
        '
        'ckCategoricalHistogramPrettyBreaks
        '
        Me.ckCategoricalHistogramPrettyBreaks.AutoSize = True
        Me.ckCategoricalHistogramPrettyBreaks.Checked = True
        Me.ckCategoricalHistogramPrettyBreaks.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCategoricalHistogramPrettyBreaks.Location = New System.Drawing.Point(3, 151)
        Me.ckCategoricalHistogramPrettyBreaks.Name = "ckCategoricalHistogramPrettyBreaks"
        Me.ckCategoricalHistogramPrettyBreaks.Size = New System.Drawing.Size(173, 20)
        Me.ckCategoricalHistogramPrettyBreaks.TabIndex = 12
        Me.ckCategoricalHistogramPrettyBreaks.Text = "Pretty bin boundaries"
        Me.ckCategoricalHistogramPrettyBreaks.AccessibleDescription = "On preserves rounded pretty boundaries. Off uses unsnapped rule-derived bin boundaries. See Help for widths, fallback and interval conventions."
        Me.ckCategoricalHistogramPrettyBreaks.UseVisualStyleBackColor = True
        '
        'ckBoxPlot_Histogram
        '
        Me.ckBoxPlot_Histogram.AutoSize = True
        Me.ckBoxPlot_Histogram.Checked = True
        Me.ckBoxPlot_Histogram.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_Histogram.Location = New System.Drawing.Point(22, 77)
        Me.ckBoxPlot_Histogram.Name = "ckBoxPlot_Histogram"
        Me.ckBoxPlot_Histogram.Size = New System.Drawing.Size(177, 20)
        Me.ckBoxPlot_Histogram.TabIndex = 5
        Me.ckBoxPlot_Histogram.Text = "Show Horizontal Box Plot"
        Me.ckBoxPlot_Histogram.UseVisualStyleBackColor = True
        '
        'ckOverlay
        '
        Me.ckOverlay.AutoSize = True
        Me.ckOverlay.Checked = True
        Me.ckOverlay.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckOverlay.Location = New System.Drawing.Point(22, 50)
        Me.ckOverlay.Name = "ckOverlay"
        Me.ckOverlay.Size = New System.Drawing.Size(195, 20)
        Me.ckOverlay.TabIndex = 4
        Me.ckOverlay.Text = "Superimpose Normal Curve"
        Me.ckOverlay.UseVisualStyleBackColor = True
        '
        'grpBinSize
        '
        Me.grpBinSize.Controls.Add(Me.optScott)
        Me.grpBinSize.Controls.Add(Me.optFreedmanDiaconis)
        Me.grpBinSize.Controls.Add(Me.optDoane)
        Me.grpBinSize.Controls.Add(Me.optSturges)
        Me.grpBinSize.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpBinSize.Location = New System.Drawing.Point(22, 115)
        Me.grpBinSize.Name = "grpBinSize"
        Me.grpBinSize.Size = New System.Drawing.Size(319, 142)
        Me.grpBinSize.TabIndex = 3
        Me.grpBinSize.TabStop = False
        Me.grpBinSize.Text = "Bin-sizing Method"
        '
        'optScott
        '
        Me.optScott.AutoSize = True
        Me.optScott.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optScott.Location = New System.Drawing.Point(18, 110)
        Me.optScott.Name = "optScott"
        Me.optScott.Size = New System.Drawing.Size(58, 20)
        Me.optScott.TabIndex = 3
        Me.optScott.Text = "Scott"
        Me.optScott.UseVisualStyleBackColor = True
        '
        'optFreedmanDiaconis
        '
        Me.optFreedmanDiaconis.AutoSize = True
        Me.optFreedmanDiaconis.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optFreedmanDiaconis.Location = New System.Drawing.Point(18, 84)
        Me.optFreedmanDiaconis.Name = "optFreedmanDiaconis"
        Me.optFreedmanDiaconis.Size = New System.Drawing.Size(147, 20)
        Me.optFreedmanDiaconis.TabIndex = 2
        Me.optFreedmanDiaconis.Text = "Freedman-Diaconis"
        Me.optFreedmanDiaconis.UseVisualStyleBackColor = True
        '
        'optDoane
        '
        Me.optDoane.AutoSize = True
        Me.optDoane.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optDoane.Location = New System.Drawing.Point(18, 58)
        Me.optDoane.Name = "optDoane"
        Me.optDoane.Size = New System.Drawing.Size(69, 20)
        Me.optDoane.TabIndex = 1
        Me.optDoane.Text = "Doane"
        Me.optDoane.UseVisualStyleBackColor = True
        '
        'optSturges
        '
        Me.optSturges.AutoSize = True
        Me.optSturges.Checked = True
        Me.optSturges.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optSturges.Location = New System.Drawing.Point(18, 32)
        Me.optSturges.Name = "optSturges"
        Me.optSturges.Size = New System.Drawing.Size(74, 20)
        Me.optSturges.TabIndex = 0
        Me.optSturges.TabStop = True
        Me.optSturges.Text = "Sturges"
        Me.optSturges.UseVisualStyleBackColor = True
        '
        'ckDescriptive_Histogram
        '
        Me.ckDescriptive_Histogram.AutoSize = True
        Me.ckDescriptive_Histogram.Checked = True
        Me.ckDescriptive_Histogram.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptive_Histogram.Location = New System.Drawing.Point(22, 24)
        Me.ckDescriptive_Histogram.Name = "ckDescriptive_Histogram"
        Me.ckDescriptive_Histogram.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptive_Histogram.TabIndex = 2
        Me.ckDescriptive_Histogram.Text = "Full Descriptive Statistics"
        Me.ckDescriptive_Histogram.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsNormalPlot
        '
        Me.TabPage_OptionsNormalPlot.Controls.Add(Me.ckDescriptive_NormalPlot)
        Me.TabPage_OptionsNormalPlot.Controls.Add(Me.grpCharts_NormalPlot)
        Me.TabPage_OptionsNormalPlot.Controls.Add(Me.grpReferenceLine)
        Me.TabPage_OptionsNormalPlot.Controls.Add(Me.grpNormalScores)
        Me.TabPage_OptionsNormalPlot.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsNormalPlot.Name = "TabPage_OptionsNormalPlot"
        Me.TabPage_OptionsNormalPlot.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsNormalPlot.TabIndex = 4
        Me.TabPage_OptionsNormalPlot.Text = "Options"
        Me.TabPage_OptionsNormalPlot.UseVisualStyleBackColor = True
        '
        'ckDescriptive_NormalPlot
        '
        Me.ckDescriptive_NormalPlot.AutoSize = True
        Me.ckDescriptive_NormalPlot.Checked = True
        Me.ckDescriptive_NormalPlot.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptive_NormalPlot.Location = New System.Drawing.Point(29, 16)
        Me.ckDescriptive_NormalPlot.Name = "ckDescriptive_NormalPlot"
        Me.ckDescriptive_NormalPlot.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptive_NormalPlot.TabIndex = 8
        Me.ckDescriptive_NormalPlot.Text = "Full Descriptive Statistics"
        Me.ckDescriptive_NormalPlot.UseVisualStyleBackColor = True
        '
        'grpCharts_NormalPlot
        '
        Me.grpCharts_NormalPlot.Controls.Add(Me.ckDetrendedNormalPlot)
        Me.grpCharts_NormalPlot.Controls.Add(Me.ckNormalPlot)
        Me.grpCharts_NormalPlot.Location = New System.Drawing.Point(29, 275)
        Me.grpCharts_NormalPlot.Name = "grpCharts_NormalPlot"
        Me.grpCharts_NormalPlot.Size = New System.Drawing.Size(339, 48)
        Me.grpCharts_NormalPlot.TabIndex = 9
        Me.grpCharts_NormalPlot.TabStop = False
        Me.grpCharts_NormalPlot.Text = "Charts"
        '
        'ckNormalPlot
        '
        Me.ckNormalPlot.AutoSize = True
        Me.ckNormalPlot.Checked = True
        Me.ckNormalPlot.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckNormalPlot.Location = New System.Drawing.Point(12, 22)
        Me.ckNormalPlot.Name = "ckNormalPlot"
        Me.ckNormalPlot.Size = New System.Drawing.Size(115, 20)
        Me.ckNormalPlot.TabIndex = 0
        Me.ckNormalPlot.TabStop = True
        Me.ckNormalPlot.Text = "Normal Q-Q Plot"
        Me.ckNormalPlot.UseVisualStyleBackColor = True
        '
        'ckDetrendedNormalPlot
        '
        Me.ckDetrendedNormalPlot.AutoSize = True
        Me.ckDetrendedNormalPlot.Location = New System.Drawing.Point(135, 22)
        Me.ckDetrendedNormalPlot.Name = "ckDetrendedNormalPlot"
        Me.ckDetrendedNormalPlot.Size = New System.Drawing.Size(185, 20)
        Me.ckDetrendedNormalPlot.TabIndex = 1
        Me.ckDetrendedNormalPlot.Text = "Detrended Normal Q-Q Plot"
        Me.ckDetrendedNormalPlot.UseVisualStyleBackColor = True
        '
        'grpReferenceLine
        '
        Me.grpReferenceLine.Controls.Add(Me.optR)
        Me.grpReferenceLine.Controls.Add(Me.optOLS)
        Me.grpReferenceLine.Controls.Add(Me.optSPSS)
        Me.grpReferenceLine.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpReferenceLine.Location = New System.Drawing.Point(29, 167)
        Me.grpReferenceLine.Name = "grpReferenceLine"
        Me.grpReferenceLine.Size = New System.Drawing.Size(339, 100)
        Me.grpReferenceLine.TabIndex = 1
        Me.grpReferenceLine.TabStop = False
        Me.grpReferenceLine.Text = "Reference Line"
        '
        'optR
        '
        Me.optR.AutoSize = True
        Me.optR.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optR.Location = New System.Drawing.Point(18, 73)
        Me.optR.Name = "optR"
        Me.optR.Size = New System.Drawing.Size(229, 20)
        Me.optR.TabIndex = 5
        Me.optR.Text = "Line trough 1st and 3rd quartile (R)"
        Me.optR.UseVisualStyleBackColor = True
        '
        'optOLS
        '
        Me.optOLS.AutoSize = True
        Me.optOLS.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optOLS.Location = New System.Drawing.Point(18, 47)
        Me.optOLS.Name = "optOLS"
        Me.optOLS.Size = New System.Drawing.Size(155, 20)
        Me.optOLS.TabIndex = 4
        Me.optOLS.Text = "OLS Regression Line"
        Me.optOLS.UseVisualStyleBackColor = True
        '
        'optSPSS
        '
        Me.optSPSS.AutoSize = True
        Me.optSPSS.Checked = True
        Me.optSPSS.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optSPSS.Location = New System.Drawing.Point(18, 21)
        Me.optSPSS.Name = "optSPSS"
        Me.optSPSS.Size = New System.Drawing.Size(257, 20)
        Me.optSPSS.TabIndex = 3
        Me.optSPSS.TabStop = True
        Me.optSPSS.Text = "Normal quatiles of scaled data (SPSS)"
        Me.optSPSS.UseVisualStyleBackColor = True
        '
        'grpNormalScores
        '
        Me.grpNormalScores.Controls.Add(Me.optVanDerWaerden)
        Me.grpNormalScores.Controls.Add(Me.optRankit)
        Me.grpNormalScores.Controls.Add(Me.optBlom)
        Me.grpNormalScores.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpNormalScores.Location = New System.Drawing.Point(29, 52)
        Me.grpNormalScores.Name = "grpNormalScores"
        Me.grpNormalScores.Size = New System.Drawing.Size(339, 100)
        Me.grpNormalScores.TabIndex = 0
        Me.grpNormalScores.TabStop = False
        Me.grpNormalScores.Text = "Normal Scores"
        '
        'optVanDerWaerden
        '
        Me.optVanDerWaerden.AutoSize = True
        Me.optVanDerWaerden.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optVanDerWaerden.Location = New System.Drawing.Point(18, 74)
        Me.optVanDerWaerden.Name = "optVanDerWaerden"
        Me.optVanDerWaerden.Size = New System.Drawing.Size(148, 20)
        Me.optVanDerWaerden.TabIndex = 2
        Me.optVanDerWaerden.Text = "van  der  Waerden's"
        Me.optVanDerWaerden.UseVisualStyleBackColor = True
        '
        'optRankit
        '
        Me.optRankit.AutoSize = True
        Me.optRankit.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optRankit.Location = New System.Drawing.Point(18, 48)
        Me.optRankit.Name = "optRankit"
        Me.optRankit.Size = New System.Drawing.Size(66, 20)
        Me.optRankit.TabIndex = 1
        Me.optRankit.Text = "Rankit"
        Me.optRankit.UseVisualStyleBackColor = True
        '
        'optBlom
        '
        Me.optBlom.AutoSize = True
        Me.optBlom.Checked = True
        Me.optBlom.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optBlom.Location = New System.Drawing.Point(18, 22)
        Me.optBlom.Name = "optBlom"
        Me.optBlom.Size = New System.Drawing.Size(69, 20)
        Me.optBlom.TabIndex = 0
        Me.optBlom.TabStop = True
        Me.optBlom.Text = "Blom's"
        Me.optBlom.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsSymmetry
        '
        Me.TabPage_OptionsSymmetry.Controls.Add(Me.ckSymmetryPlot)
        Me.TabPage_OptionsSymmetry.Controls.Add(Me.ckDescriptive_Symmetry)
        Me.TabPage_OptionsSymmetry.Controls.Add(Me.grpSymmetryTest)
        Me.TabPage_OptionsSymmetry.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsSymmetry.Name = "TabPage_OptionsSymmetry"
        Me.TabPage_OptionsSymmetry.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsSymmetry.TabIndex = 5
        Me.TabPage_OptionsSymmetry.Text = "Options"
        Me.TabPage_OptionsSymmetry.UseVisualStyleBackColor = True
        '
        'ckSymmetryPlot
        '
        Me.ckSymmetryPlot.AutoSize = True
        Me.ckSymmetryPlot.Checked = True
        Me.ckSymmetryPlot.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckSymmetryPlot.Location = New System.Drawing.Point(22, 155)
        Me.ckSymmetryPlot.Name = "ckSymmetryPlot"
        Me.ckSymmetryPlot.Size = New System.Drawing.Size(115, 20)
        Me.ckSymmetryPlot.TabIndex = 8
        Me.ckSymmetryPlot.Text = "Symmetry Plot"
        Me.ckSymmetryPlot.UseVisualStyleBackColor = True
        '
        'ckDescriptive_Symmetry
        '
        Me.ckDescriptive_Symmetry.AutoSize = True
        Me.ckDescriptive_Symmetry.Checked = True
        Me.ckDescriptive_Symmetry.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptive_Symmetry.Location = New System.Drawing.Point(22, 129)
        Me.ckDescriptive_Symmetry.Name = "ckDescriptive_Symmetry"
        Me.ckDescriptive_Symmetry.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptive_Symmetry.TabIndex = 7
        Me.ckDescriptive_Symmetry.Text = "Full Descriptive Statistics"
        Me.ckDescriptive_Symmetry.UseVisualStyleBackColor = True
        '
        'grpSymmetryTest
        '
        Me.grpSymmetryTest.Controls.Add(Me.optCM)
        Me.grpSymmetryTest.Controls.Add(Me.optMGG)
        Me.grpSymmetryTest.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpSymmetryTest.Location = New System.Drawing.Point(22, 34)
        Me.grpSymmetryTest.Name = "grpSymmetryTest"
        Me.grpSymmetryTest.Size = New System.Drawing.Size(252, 73)
        Me.grpSymmetryTest.TabIndex = 6
        Me.grpSymmetryTest.TabStop = False
        Me.grpSymmetryTest.Text = "(A)Symmetry Test"
        '
        'optCM
        '
        Me.optCM.AutoSize = True
        Me.optCM.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCM.Location = New System.Drawing.Point(6, 47)
        Me.optCM.Name = "optCM"
        Me.optCM.Size = New System.Drawing.Size(150, 20)
        Me.optCM.TabIndex = 1
        Me.optCM.Text = "Cabilio-Masaro Test"
        Me.optCM.UseVisualStyleBackColor = True
        '
        'optMGG
        '
        Me.optMGG.AutoSize = True
        Me.optMGG.Checked = True
        Me.optMGG.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optMGG.Location = New System.Drawing.Point(6, 21)
        Me.optMGG.Name = "optMGG"
        Me.optMGG.Size = New System.Drawing.Size(171, 20)
        Me.optMGG.TabIndex = 0
        Me.optMGG.TabStop = True
        Me.optMGG.Text = "Miao-Gel-Gastwirth Test"
        Me.optMGG.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsOutliers
        '
        Me.TabPage_OptionsOutliers.Controls.Add(Me.ckBoxPlot_Outliers)
        Me.TabPage_OptionsOutliers.Controls.Add(Me.grpOutlierTests)
        Me.TabPage_OptionsOutliers.Controls.Add(Me.ckDescriptive_Outliers)
        Me.TabPage_OptionsOutliers.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.TabPage_OptionsOutliers.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsOutliers.Name = "TabPage_OptionsOutliers"
        Me.TabPage_OptionsOutliers.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsOutliers.TabIndex = 6
        Me.TabPage_OptionsOutliers.Text = "Options"
        Me.TabPage_OptionsOutliers.UseVisualStyleBackColor = True
        '
        'ckBoxPlot_Outliers
        '
        Me.ckBoxPlot_Outliers.AutoSize = True
        Me.ckBoxPlot_Outliers.Checked = True
        Me.ckBoxPlot_Outliers.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_Outliers.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckBoxPlot_Outliers.Location = New System.Drawing.Point(18, 45)
        Me.ckBoxPlot_Outliers.Name = "ckBoxPlot_Outliers"
        Me.ckBoxPlot_Outliers.Size = New System.Drawing.Size(163, 20)
        Me.ckBoxPlot_Outliers.TabIndex = 10
        Me.ckBoxPlot_Outliers.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot_Outliers.UseVisualStyleBackColor = True
        '
        'grpOutlierTests
        '
        Me.grpOutlierTests.Controls.Add(Me.lblAlphaOutliers)
        Me.grpOutlierTests.Controls.Add(Me.spinBtnAlphaOutliers)
        Me.grpOutlierTests.Controls.Add(Me.optRosner)
        Me.grpOutlierTests.Controls.Add(Me.optGrubbs)
        Me.grpOutlierTests.Location = New System.Drawing.Point(18, 88)
        Me.grpOutlierTests.Name = "grpOutlierTests"
        Me.grpOutlierTests.Size = New System.Drawing.Size(323, 129)
        Me.grpOutlierTests.TabIndex = 9
        Me.grpOutlierTests.TabStop = False
        Me.grpOutlierTests.Text = "Outlier Test"
        '
        'lblAlphaOutliers
        '
        Me.lblAlphaOutliers.AutoSize = True
        Me.lblAlphaOutliers.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblAlphaOutliers.Location = New System.Drawing.Point(17, 32)
        Me.lblAlphaOutliers.Name = "lblAlphaOutliers"
        Me.lblAlphaOutliers.Size = New System.Drawing.Size(41, 16)
        Me.lblAlphaOutliers.TabIndex = 3
        Me.lblAlphaOutliers.Text = "alpha"
        '
        'spinBtnAlphaOutliers
        '
        Me.spinBtnAlphaOutliers.DecimalPlaces = 3
        Me.spinBtnAlphaOutliers.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.spinBtnAlphaOutliers.Increment = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlphaOutliers.Location = New System.Drawing.Point(65, 30)
        Me.spinBtnAlphaOutliers.Maximum = New Decimal(New Integer() {999, 0, 0, 196608})
        Me.spinBtnAlphaOutliers.Minimum = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlphaOutliers.Name = "spinBtnAlphaOutliers"
        Me.spinBtnAlphaOutliers.Size = New System.Drawing.Size(67, 22)
        Me.spinBtnAlphaOutliers.TabIndex = 2
        Me.spinBtnAlphaOutliers.Value = New Decimal(New Integer() {5, 0, 0, 131072})
        '
        'optRosner
        '
        Me.optRosner.AutoSize = True
        Me.optRosner.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optRosner.Location = New System.Drawing.Point(15, 81)
        Me.optRosner.Name = "optRosner"
        Me.optRosner.Size = New System.Drawing.Size(300, 20)
        Me.optRosner.TabIndex = 1
        Me.optRosner.Text = " Rosner Generalized ESD Test (<= 10 outliers)"
        Me.optRosner.UseVisualStyleBackColor = True
        '
        'optGrubbs
        '
        Me.optGrubbs.AutoSize = True
        Me.optGrubbs.Checked = True
        Me.optGrubbs.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optGrubbs.Location = New System.Drawing.Point(15, 55)
        Me.optGrubbs.Name = "optGrubbs"
        Me.optGrubbs.Size = New System.Drawing.Size(188, 20)
        Me.optGrubbs.TabIndex = 0
        Me.optGrubbs.TabStop = True
        Me.optGrubbs.Text = "Grubbs Test (single outlier)"
        Me.optGrubbs.UseVisualStyleBackColor = True
        '
        'ckDescriptive_Outliers
        '
        Me.ckDescriptive_Outliers.AutoSize = True
        Me.ckDescriptive_Outliers.Checked = True
        Me.ckDescriptive_Outliers.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptive_Outliers.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckDescriptive_Outliers.Location = New System.Drawing.Point(18, 19)
        Me.ckDescriptive_Outliers.Name = "ckDescriptive_Outliers"
        Me.ckDescriptive_Outliers.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptive_Outliers.TabIndex = 8
        Me.ckDescriptive_Outliers.Text = "Full Descriptive Statistics"
        Me.ckDescriptive_Outliers.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsUTT
        '
        Me.TabPage_OptionsUTT.Controls.Add(Me.lblMarginHint_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.tbMargin_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.lblMargin_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.grpVarianceModel_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.grpHypothesisType_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.lblAlpha_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.spinBtnAlpha_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.ckBoxPlot_UTT)
        Me.TabPage_OptionsUTT.Controls.Add(Me.ckDescriptiveStatistics_UTT)
        Me.TabPage_OptionsUTT.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsUTT.Name = "TabPage_OptionsUTT"
        Me.TabPage_OptionsUTT.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsUTT.TabIndex = 7
        Me.TabPage_OptionsUTT.Text = "Options"
        Me.TabPage_OptionsUTT.UseVisualStyleBackColor = True
        '
        'lblMarginHint_UTT
        '
        Me.lblMarginHint_UTT.AutoSize = True
        Me.lblMarginHint_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblMarginHint_UTT.Location = New System.Drawing.Point(10, 240)
        Me.lblMarginHint_UTT.Name = "lblMarginHint_UTT"
        Me.lblMarginHint_UTT.Size = New System.Drawing.Size(362, 16)
        Me.lblMarginHint_UTT.TabIndex = 16
        Me.lblMarginHint_UTT.Text = "Enter a positive margin on the (Experimental - Control) scale."
        '
        'tbMargin_UTT
        '
        Me.tbMargin_UTT.Location = New System.Drawing.Point(191, 208)
        Me.tbMargin_UTT.Name = "tbMargin_UTT"
        Me.tbMargin_UTT.Size = New System.Drawing.Size(100, 22)
        Me.tbMargin_UTT.TabIndex = 15
        '
        'lblMargin_UTT
        '
        Me.lblMargin_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblMargin_UTT.ImageAlign = System.Drawing.ContentAlignment.TopLeft
        Me.lblMargin_UTT.Location = New System.Drawing.Point(28, 211)
        Me.lblMargin_UTT.Name = "lblMargin_UTT"
        Me.lblMargin_UTT.Size = New System.Drawing.Size(148, 19)
        Me.lblMargin_UTT.TabIndex = 14
        Me.lblMargin_UTT.Text = "Margin:"
        Me.lblMargin_UTT.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        '
        'grpVarianceModel_UTT
        '
        Me.grpVarianceModel_UTT.Controls.Add(Me.optVarianceEqual_UTT)
        Me.grpVarianceModel_UTT.Controls.Add(Me.optVarianceWelch_UTT)
        Me.grpVarianceModel_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpVarianceModel_UTT.Location = New System.Drawing.Point(191, 79)
        Me.grpVarianceModel_UTT.Name = "grpVarianceModel_UTT"
        Me.grpVarianceModel_UTT.Size = New System.Drawing.Size(245, 114)
        Me.grpVarianceModel_UTT.TabIndex = 13
        Me.grpVarianceModel_UTT.TabStop = False
        Me.grpVarianceModel_UTT.Text = "Variance assumption"
        '
        'optVarianceEqual_UTT
        '
        Me.optVarianceEqual_UTT.AutoSize = True
        Me.optVarianceEqual_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optVarianceEqual_UTT.Location = New System.Drawing.Point(15, 56)
        Me.optVarianceEqual_UTT.Name = "optVarianceEqual_UTT"
        Me.optVarianceEqual_UTT.Size = New System.Drawing.Size(179, 20)
        Me.optVarianceEqual_UTT.TabIndex = 4
        Me.optVarianceEqual_UTT.Text = "Equal variances (pooled)"
        Me.optVarianceEqual_UTT.UseVisualStyleBackColor = True
        '
        'optVarianceWelch_UTT
        '
        Me.optVarianceWelch_UTT.AutoSize = True
        Me.optVarianceWelch_UTT.Checked = True
        Me.optVarianceWelch_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optVarianceWelch_UTT.Location = New System.Drawing.Point(15, 30)
        Me.optVarianceWelch_UTT.Name = "optVarianceWelch_UTT"
        Me.optVarianceWelch_UTT.Size = New System.Drawing.Size(187, 20)
        Me.optVarianceWelch_UTT.TabIndex = 3
        Me.optVarianceWelch_UTT.TabStop = True
        Me.optVarianceWelch_UTT.Text = "Welch (unequal variances)"
        Me.optVarianceWelch_UTT.UseVisualStyleBackColor = True
        '
        'grpHypothesisType_UTT
        '
        Me.grpHypothesisType_UTT.Controls.Add(Me.optHypothesisEquivalence_UTT)
        Me.grpHypothesisType_UTT.Controls.Add(Me.optHypothesisNonInferiority_UTT)
        Me.grpHypothesisType_UTT.Controls.Add(Me.optHypothesisSuperiority_UTT)
        Me.grpHypothesisType_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpHypothesisType_UTT.Location = New System.Drawing.Point(13, 79)
        Me.grpHypothesisType_UTT.Name = "grpHypothesisType_UTT"
        Me.grpHypothesisType_UTT.Size = New System.Drawing.Size(163, 114)
        Me.grpHypothesisType_UTT.TabIndex = 12
        Me.grpHypothesisType_UTT.TabStop = False
        Me.grpHypothesisType_UTT.Text = "Hypothesis type"
        '
        'optHypothesisEquivalence_UTT
        '
        Me.optHypothesisEquivalence_UTT.AutoSize = True
        Me.optHypothesisEquivalence_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optHypothesisEquivalence_UTT.Location = New System.Drawing.Point(15, 82)
        Me.optHypothesisEquivalence_UTT.Name = "optHypothesisEquivalence_UTT"
        Me.optHypothesisEquivalence_UTT.Size = New System.Drawing.Size(103, 20)
        Me.optHypothesisEquivalence_UTT.TabIndex = 5
        Me.optHypothesisEquivalence_UTT.Text = "Equivalence"
        Me.optHypothesisEquivalence_UTT.UseVisualStyleBackColor = True
        '
        'optHypothesisNonInferiority_UTT
        '
        Me.optHypothesisNonInferiority_UTT.AutoSize = True
        Me.optHypothesisNonInferiority_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optHypothesisNonInferiority_UTT.Location = New System.Drawing.Point(15, 56)
        Me.optHypothesisNonInferiority_UTT.Name = "optHypothesisNonInferiority_UTT"
        Me.optHypothesisNonInferiority_UTT.Size = New System.Drawing.Size(106, 20)
        Me.optHypothesisNonInferiority_UTT.TabIndex = 4
        Me.optHypothesisNonInferiority_UTT.Text = "NonInferiority"
        Me.optHypothesisNonInferiority_UTT.UseVisualStyleBackColor = True
        '
        'optHypothesisSuperiority_UTT
        '
        Me.optHypothesisSuperiority_UTT.AutoSize = True
        Me.optHypothesisSuperiority_UTT.Checked = True
        Me.optHypothesisSuperiority_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optHypothesisSuperiority_UTT.Location = New System.Drawing.Point(15, 30)
        Me.optHypothesisSuperiority_UTT.Name = "optHypothesisSuperiority_UTT"
        Me.optHypothesisSuperiority_UTT.Size = New System.Drawing.Size(92, 20)
        Me.optHypothesisSuperiority_UTT.TabIndex = 3
        Me.optHypothesisSuperiority_UTT.TabStop = True
        Me.optHypothesisSuperiority_UTT.Text = "Superiority"
        Me.optHypothesisSuperiority_UTT.UseVisualStyleBackColor = True
        '
        'lblAlpha_UTT
        '
        Me.lblAlpha_UTT.AutoSize = True
        Me.lblAlpha_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblAlpha_UTT.Location = New System.Drawing.Point(243, 45)
        Me.lblAlpha_UTT.Name = "lblAlpha_UTT"
        Me.lblAlpha_UTT.Size = New System.Drawing.Size(111, 16)
        Me.lblAlpha_UTT.TabIndex = 11
        Me.lblAlpha_UTT.Text = "Two-sided alpha:"
        '
        'spinBtnAlpha_UTT
        '
        Me.spinBtnAlpha_UTT.DecimalPlaces = 3
        Me.spinBtnAlpha_UTT.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.spinBtnAlpha_UTT.Increment = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlpha_UTT.Location = New System.Drawing.Point(369, 43)
        Me.spinBtnAlpha_UTT.Maximum = New Decimal(New Integer() {999, 0, 0, 196608})
        Me.spinBtnAlpha_UTT.Minimum = New Decimal(New Integer() {1, 0, 0, 196608})
        Me.spinBtnAlpha_UTT.Name = "spinBtnAlpha_UTT"
        Me.spinBtnAlpha_UTT.Size = New System.Drawing.Size(67, 22)
        Me.spinBtnAlpha_UTT.TabIndex = 10
        Me.spinBtnAlpha_UTT.Value = New Decimal(New Integer() {5, 0, 0, 131072})
        '
        'ckBoxPlot_UTT
        '
        Me.ckBoxPlot_UTT.AutoSize = True
        Me.ckBoxPlot_UTT.Checked = True
        Me.ckBoxPlot_UTT.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxPlot_UTT.Location = New System.Drawing.Point(13, 17)
        Me.ckBoxPlot_UTT.Name = "ckBoxPlot_UTT"
        Me.ckBoxPlot_UTT.Size = New System.Drawing.Size(163, 20)
        Me.ckBoxPlot_UTT.TabIndex = 9
        Me.ckBoxPlot_UTT.Text = "Box and Whiskers Plot"
        Me.ckBoxPlot_UTT.UseVisualStyleBackColor = True
        '
        'ckDescriptiveStatistics_UTT
        '
        Me.ckDescriptiveStatistics_UTT.AutoSize = True
        Me.ckDescriptiveStatistics_UTT.Checked = True
        Me.ckDescriptiveStatistics_UTT.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptiveStatistics_UTT.Location = New System.Drawing.Point(13, 43)
        Me.ckDescriptiveStatistics_UTT.Name = "ckDescriptiveStatistics_UTT"
        Me.ckDescriptiveStatistics_UTT.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptiveStatistics_UTT.TabIndex = 8
        Me.ckDescriptiveStatistics_UTT.Text = "Full Descriptive Statistics"
        Me.ckDescriptiveStatistics_UTT.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsCategoricalHistogram
        '
        Me.TabPage_OptionsCategoricalHistogram.Controls.Add(Me.grpCatHistAppearance)
        Me.TabPage_OptionsCategoricalHistogram.Controls.Add(Me.ckCategoricalHistogramPrettyBreaks)
        Me.TabPage_OptionsCategoricalHistogram.Controls.Add(Me.grpCatHistPlotType)
        Me.TabPage_OptionsCategoricalHistogram.Controls.Add(Me.grpCatHistBinSize)
        Me.TabPage_OptionsCategoricalHistogram.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsCategoricalHistogram.Name = "TabPage_OptionsCategoricalHistogram"
        Me.TabPage_OptionsCategoricalHistogram.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsCategoricalHistogram.TabIndex = 8
        Me.TabPage_OptionsCategoricalHistogram.Text = "Options"
        Me.TabPage_OptionsCategoricalHistogram.UseVisualStyleBackColor = True
        '
        'grpCatHistAppearance
        '
        Me.grpCatHistAppearance.Controls.Add(Me.cmbCatHistPalette)
        Me.grpCatHistAppearance.Controls.Add(Me.lblCatHistPalette)
        Me.grpCatHistAppearance.Controls.Add(Me.nudCatHistSeriesOverlap)
        Me.grpCatHistAppearance.Controls.Add(Me.lblCatHistSeriesOverlap)
        Me.grpCatHistAppearance.Controls.Add(Me.nudCatHistGapWidth)
        Me.grpCatHistAppearance.Controls.Add(Me.lblCatHistGapWidth)
        Me.grpCatHistAppearance.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCatHistAppearance.Location = New System.Drawing.Point(3, 204)
        Me.grpCatHistAppearance.Name = "grpCatHistAppearance"
        Me.grpCatHistAppearance.Size = New System.Drawing.Size(446, 128)
        Me.grpCatHistAppearance.TabIndex = 5
        Me.grpCatHistAppearance.TabStop = False
        Me.grpCatHistAppearance.Text = "Appearance"
        '
        'cmbCatHistPalette
        '
        Me.cmbCatHistPalette.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCatHistPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCatHistPalette.FormattingEnabled = True
        Me.cmbCatHistPalette.Location = New System.Drawing.Point(136, 83)
        Me.cmbCatHistPalette.Name = "cmbCatHistPalette"
        Me.cmbCatHistPalette.Size = New System.Drawing.Size(186, 24)
        Me.cmbCatHistPalette.TabIndex = 9
        '
        'lblCatHistPalette
        '
        Me.lblCatHistPalette.AutoSize = True
        Me.lblCatHistPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCatHistPalette.Location = New System.Drawing.Point(6, 87)
        Me.lblCatHistPalette.Name = "lblCatHistPalette"
        Me.lblCatHistPalette.Size = New System.Drawing.Size(124, 16)
        Me.lblCatHistPalette.TabIndex = 8
        Me.lblCatHistPalette.Text = "Group color palette:"
        '
        'nudCatHistSeriesOverlap
        '
        Me.nudCatHistSeriesOverlap.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudCatHistSeriesOverlap.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudCatHistSeriesOverlap.Location = New System.Drawing.Point(136, 55)
        Me.nudCatHistSeriesOverlap.Minimum = New Decimal(New Integer() {100, 0, 0, -2147483648})
        Me.nudCatHistSeriesOverlap.Name = "nudCatHistSeriesOverlap"
        Me.nudCatHistSeriesOverlap.Size = New System.Drawing.Size(54, 22)
        Me.nudCatHistSeriesOverlap.TabIndex = 7
        '
        'lblCatHistSeriesOverlap
        '
        Me.lblCatHistSeriesOverlap.AutoSize = True
        Me.lblCatHistSeriesOverlap.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCatHistSeriesOverlap.Location = New System.Drawing.Point(6, 57)
        Me.lblCatHistSeriesOverlap.Name = "lblCatHistSeriesOverlap"
        Me.lblCatHistSeriesOverlap.Size = New System.Drawing.Size(98, 16)
        Me.lblCatHistSeriesOverlap.TabIndex = 6
        Me.lblCatHistSeriesOverlap.Text = "Series overlap:"
        '
        'nudCatHistGapWidth
        '
        Me.nudCatHistGapWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudCatHistGapWidth.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudCatHistGapWidth.Location = New System.Drawing.Point(136, 27)
        Me.nudCatHistGapWidth.Maximum = New Decimal(New Integer() {500, 0, 0, 0})
        Me.nudCatHistGapWidth.Name = "nudCatHistGapWidth"
        Me.nudCatHistGapWidth.Size = New System.Drawing.Size(54, 22)
        Me.nudCatHistGapWidth.TabIndex = 5
        Me.nudCatHistGapWidth.Value = New Decimal(New Integer() {30, 0, 0, 0})
        '
        'lblCatHistGapWidth
        '
        Me.lblCatHistGapWidth.AutoSize = True
        Me.lblCatHistGapWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCatHistGapWidth.Location = New System.Drawing.Point(6, 29)
        Me.lblCatHistGapWidth.Name = "lblCatHistGapWidth"
        Me.lblCatHistGapWidth.Size = New System.Drawing.Size(69, 16)
        Me.lblCatHistGapWidth.TabIndex = 4
        Me.lblCatHistGapWidth.Text = "Gap width:"
        '
        'grpCatHistPlotType
        '
        Me.grpCatHistPlotType.Controls.Add(Me.optCatHistComparativeVertical)
        Me.grpCatHistPlotType.Controls.Add(Me.optCatHistComparativeHorizontal)
        Me.grpCatHistPlotType.Controls.Add(Me.optCatHistDifferentSampleSizes)
        Me.grpCatHistPlotType.Controls.Add(Me.optCatHistStackedBar)
        Me.grpCatHistPlotType.Controls.Add(Me.optCatHistBarsWithLegend)
        Me.grpCatHistPlotType.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCatHistPlotType.Location = New System.Drawing.Point(182, 3)
        Me.grpCatHistPlotType.Name = "grpCatHistPlotType"
        Me.grpCatHistPlotType.Size = New System.Drawing.Size(267, 195)
        Me.grpCatHistPlotType.TabIndex = 5
        Me.grpCatHistPlotType.TabStop = False
        Me.grpCatHistPlotType.Text = "Histogram Type"
        '
        'optCatHistComparativeVertical
        '
        Me.optCatHistComparativeVertical.AutoSize = True
        Me.optCatHistComparativeVertical.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistComparativeVertical.Location = New System.Drawing.Point(17, 151)
        Me.optCatHistComparativeVertical.Name = "optCatHistComparativeVertical"
        Me.optCatHistComparativeVertical.Size = New System.Drawing.Size(213, 20)
        Me.optCatHistComparativeVertical.TabIndex = 5
        Me.optCatHistComparativeVertical.Text = "Comparative histogram vertical"
        Me.optCatHistComparativeVertical.UseVisualStyleBackColor = True
        '
        'optCatHistComparativeHorizontal
        '
        Me.optCatHistComparativeHorizontal.AutoSize = True
        Me.optCatHistComparativeHorizontal.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistComparativeHorizontal.Location = New System.Drawing.Point(18, 125)
        Me.optCatHistComparativeHorizontal.Name = "optCatHistComparativeHorizontal"
        Me.optCatHistComparativeHorizontal.Size = New System.Drawing.Size(227, 20)
        Me.optCatHistComparativeHorizontal.TabIndex = 4
        Me.optCatHistComparativeHorizontal.Text = "Comparative histogram horizontal"
        Me.optCatHistComparativeHorizontal.UseVisualStyleBackColor = True
        '
        'optCatHistDifferentSampleSizes
        '
        Me.optCatHistDifferentSampleSizes.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistDifferentSampleSizes.Location = New System.Drawing.Point(18, 73)
        Me.optCatHistDifferentSampleSizes.Name = "optCatHistDifferentSampleSizes"
        Me.optCatHistDifferentSampleSizes.Size = New System.Drawing.Size(190, 46)
        Me.optCatHistDifferentSampleSizes.TabIndex = 3
        Me.optCatHistDifferentSampleSizes.Text = "Grouped bars (frequency / different sample sizes)"
        Me.optCatHistDifferentSampleSizes.UseVisualStyleBackColor = True
        '
        'optCatHistStackedBar
        '
        Me.optCatHistStackedBar.AutoSize = True
        Me.optCatHistStackedBar.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistStackedBar.Location = New System.Drawing.Point(18, 47)
        Me.optCatHistStackedBar.Name = "optCatHistStackedBar"
        Me.optCatHistStackedBar.Size = New System.Drawing.Size(162, 20)
        Me.optCatHistStackedBar.TabIndex = 1
        Me.optCatHistStackedBar.Text = "Stacked bars (density)"
        Me.optCatHistStackedBar.UseVisualStyleBackColor = True
        '
        'optCatHistBarsWithLegend
        '
        Me.optCatHistBarsWithLegend.AutoSize = True
        Me.optCatHistBarsWithLegend.Checked = True
        Me.optCatHistBarsWithLegend.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistBarsWithLegend.Location = New System.Drawing.Point(18, 21)
        Me.optCatHistBarsWithLegend.Name = "optCatHistBarsWithLegend"
        Me.optCatHistBarsWithLegend.Size = New System.Drawing.Size(165, 20)
        Me.optCatHistBarsWithLegend.TabIndex = 0
        Me.optCatHistBarsWithLegend.TabStop = True
        Me.optCatHistBarsWithLegend.Text = "Grouped bars (density)"
        Me.optCatHistBarsWithLegend.UseVisualStyleBackColor = True
        '
        'grpCatHistBinSize
        '
        Me.grpCatHistBinSize.Controls.Add(Me.optCatHistScott)
        Me.grpCatHistBinSize.Controls.Add(Me.optCatHistFreedmanDiaconis)
        Me.grpCatHistBinSize.Controls.Add(Me.optCatHistDoan)
        Me.grpCatHistBinSize.Controls.Add(Me.optCatHistSturges)
        Me.grpCatHistBinSize.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCatHistBinSize.Location = New System.Drawing.Point(3, 3)
        Me.grpCatHistBinSize.Name = "grpCatHistBinSize"
        Me.grpCatHistBinSize.Size = New System.Drawing.Size(173, 128)
        Me.grpCatHistBinSize.TabIndex = 4
        Me.grpCatHistBinSize.TabStop = False
        Me.grpCatHistBinSize.Text = "Bin-sizing Method"
        '
        'optCatHistScott
        '
        Me.optCatHistScott.AutoSize = True
        Me.optCatHistScott.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistScott.Location = New System.Drawing.Point(18, 99)
        Me.optCatHistScott.Name = "optCatHistScott"
        Me.optCatHistScott.Size = New System.Drawing.Size(58, 20)
        Me.optCatHistScott.TabIndex = 3
        Me.optCatHistScott.Text = "Scott"
        Me.optCatHistScott.UseVisualStyleBackColor = True
        '
        'optCatHistFreedmanDiaconis
        '
        Me.optCatHistFreedmanDiaconis.AutoSize = True
        Me.optCatHistFreedmanDiaconis.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistFreedmanDiaconis.Location = New System.Drawing.Point(18, 73)
        Me.optCatHistFreedmanDiaconis.Name = "optCatHistFreedmanDiaconis"
        Me.optCatHistFreedmanDiaconis.Size = New System.Drawing.Size(147, 20)
        Me.optCatHistFreedmanDiaconis.TabIndex = 2
        Me.optCatHistFreedmanDiaconis.Text = "Freedman-Diaconis"
        Me.optCatHistFreedmanDiaconis.UseVisualStyleBackColor = True
        '
        'optCatHistDoan
        '
        Me.optCatHistDoan.AutoSize = True
        Me.optCatHistDoan.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistDoan.Location = New System.Drawing.Point(18, 47)
        Me.optCatHistDoan.Name = "optCatHistDoan"
        Me.optCatHistDoan.Size = New System.Drawing.Size(69, 20)
        Me.optCatHistDoan.TabIndex = 1
        Me.optCatHistDoan.Text = "Doane"
        Me.optCatHistDoan.UseVisualStyleBackColor = True
        '
        'optCatHistSturges
        '
        Me.optCatHistSturges.AutoSize = True
        Me.optCatHistSturges.Checked = True
        Me.optCatHistSturges.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCatHistSturges.Location = New System.Drawing.Point(18, 21)
        Me.optCatHistSturges.Name = "optCatHistSturges"
        Me.optCatHistSturges.Size = New System.Drawing.Size(74, 20)
        Me.optCatHistSturges.TabIndex = 0
        Me.optCatHistSturges.TabStop = True
        Me.optCatHistSturges.Text = "Sturges"
        Me.optCatHistSturges.UseVisualStyleBackColor = True
        '
        'TabPage_OptionsViolin
        '
        Me.TabPage_OptionsViolin.AutoScroll = True
        Me.TabPage_OptionsViolin.Controls.Add(Me.grpScalingDisplay)
        Me.TabPage_OptionsViolin.Controls.Add(Me.grpViolinDensity)
        Me.TabPage_OptionsViolin.Controls.Add(Me.grpAppearnceViolin)
        Me.TabPage_OptionsViolin.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsViolin.Name = "TabPage_OptionsViolin"
        Me.TabPage_OptionsViolin.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsViolin.TabIndex = 9
        Me.TabPage_OptionsViolin.Text = "Options"
        Me.TabPage_OptionsViolin.UseVisualStyleBackColor = True
        '
        'grpScalingDisplay
        '
        Me.grpScalingDisplay.Controls.Add(Me.cbViolinConnectMeans)
        Me.grpScalingDisplay.Controls.Add(Me.cbViolinConnectMinima)
        Me.grpScalingDisplay.Controls.Add(Me.cbViolinConnectMaxima)
        Me.grpScalingDisplay.Controls.Add(Me.cmdViolinTrimDensity)
        Me.grpScalingDisplay.Controls.Add(Me.cmdViolinIndividualObs)
        Me.grpScalingDisplay.Controls.Add(Me.cmdViolinMean)
        Me.grpScalingDisplay.Controls.Add(Me.cmdViolinMedian)
        Me.grpScalingDisplay.Controls.Add(Me.cbViolinInnerBoxPlot)
        Me.grpScalingDisplay.Controls.Add(Me.cmdViolinScaling)
        Me.grpScalingDisplay.Controls.Add(Me.lblViolinScaling)
        Me.grpScalingDisplay.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpScalingDisplay.Location = New System.Drawing.Point(3, 82)
        Me.grpScalingDisplay.Name = "grpScalingDisplay"
        Me.grpScalingDisplay.Size = New System.Drawing.Size(446, 123)
        Me.grpScalingDisplay.TabIndex = 12
        Me.grpScalingDisplay.TabStop = False
        Me.grpScalingDisplay.Text = "Scaling and Display"
        '
        'cbViolinConnectMeans
        '
        Me.cbViolinConnectMeans.AutoSize = True
        Me.cbViolinConnectMeans.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinConnectMeans.Location = New System.Drawing.Point(11, 92)
        Me.cbViolinConnectMeans.Name = "cbViolinConnectMeans"
        Me.cbViolinConnectMeans.Size = New System.Drawing.Size(122, 20)
        Me.cbViolinConnectMeans.TabIndex = 15
        Me.cbViolinConnectMeans.Text = "Connect means"
        Me.cbViolinConnectMeans.UseVisualStyleBackColor = True
        '
        'cbViolinConnectMinima
        '
        Me.cbViolinConnectMinima.AutoSize = True
        Me.cbViolinConnectMinima.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinConnectMinima.Location = New System.Drawing.Point(183, 92)
        Me.cbViolinConnectMinima.Name = "cbViolinConnectMinima"
        Me.cbViolinConnectMinima.Size = New System.Drawing.Size(102, 20)
        Me.cbViolinConnectMinima.TabIndex = 16
        Me.cbViolinConnectMinima.Text = "Connect min"
        Me.cbViolinConnectMinima.UseVisualStyleBackColor = True
        '
        'cbViolinConnectMaxima
        '
        Me.cbViolinConnectMaxima.AutoSize = True
        Me.cbViolinConnectMaxima.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinConnectMaxima.Location = New System.Drawing.Point(327, 92)
        Me.cbViolinConnectMaxima.Name = "cbViolinConnectMaxima"
        Me.cbViolinConnectMaxima.Size = New System.Drawing.Size(106, 20)
        Me.cbViolinConnectMaxima.TabIndex = 17
        Me.cbViolinConnectMaxima.Text = "Connect max"
        Me.cbViolinConnectMaxima.UseVisualStyleBackColor = True
        '
        'cmdViolinTrimDensity
        '
        Me.cmdViolinTrimDensity.AutoSize = True
        Me.cmdViolinTrimDensity.Checked = True
        Me.cmdViolinTrimDensity.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cmdViolinTrimDensity.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdViolinTrimDensity.Location = New System.Drawing.Point(184, 71)
        Me.cmdViolinTrimDensity.Name = "cmdViolinTrimDensity"
        Me.cmdViolinTrimDensity.Size = New System.Drawing.Size(184, 20)
        Me.cmdViolinTrimDensity.TabIndex = 14
        Me.cmdViolinTrimDensity.Text = "Trim density to data range"
        Me.cmdViolinTrimDensity.UseVisualStyleBackColor = True
        '
        'cmdViolinIndividualObs
        '
        Me.cmdViolinIndividualObs.AutoSize = True
        Me.cmdViolinIndividualObs.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdViolinIndividualObs.Location = New System.Drawing.Point(11, 71)
        Me.cmdViolinIndividualObs.Name = "cmdViolinIndividualObs"
        Me.cmdViolinIndividualObs.Size = New System.Drawing.Size(167, 20)
        Me.cmdViolinIndividualObs.TabIndex = 13
        Me.cmdViolinIndividualObs.Text = "Individual observations"
        Me.cmdViolinIndividualObs.UseVisualStyleBackColor = True
        '
        'cmdViolinMean
        '
        Me.cmdViolinMean.AutoSize = True
        Me.cmdViolinMean.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdViolinMean.Location = New System.Drawing.Point(368, 51)
        Me.cmdViolinMean.Name = "cmdViolinMean"
        Me.cmdViolinMean.Size = New System.Drawing.Size(63, 20)
        Me.cmdViolinMean.TabIndex = 12
        Me.cmdViolinMean.Text = "Mean"
        Me.cmdViolinMean.UseVisualStyleBackColor = True
        '
        'cmdViolinMedian
        '
        Me.cmdViolinMedian.AutoSize = True
        Me.cmdViolinMedian.Checked = True
        Me.cmdViolinMedian.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cmdViolinMedian.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdViolinMedian.Location = New System.Drawing.Point(184, 51)
        Me.cmdViolinMedian.Name = "cmdViolinMedian"
        Me.cmdViolinMedian.Size = New System.Drawing.Size(74, 20)
        Me.cmdViolinMedian.TabIndex = 11
        Me.cmdViolinMedian.Text = "Median"
        Me.cmdViolinMedian.UseVisualStyleBackColor = True
        '
        'cbViolinInnerBoxPlot
        '
        Me.cbViolinInnerBoxPlot.AutoSize = True
        Me.cbViolinInnerBoxPlot.Checked = True
        Me.cbViolinInnerBoxPlot.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cbViolinInnerBoxPlot.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinInnerBoxPlot.Location = New System.Drawing.Point(11, 51)
        Me.cbViolinInnerBoxPlot.Name = "cbViolinInnerBoxPlot"
        Me.cbViolinInnerBoxPlot.Size = New System.Drawing.Size(108, 20)
        Me.cbViolinInnerBoxPlot.TabIndex = 10
        Me.cbViolinInnerBoxPlot.Text = "Inner box plot"
        Me.cbViolinInnerBoxPlot.UseVisualStyleBackColor = True
        '
        'cmdViolinScaling
        '
        Me.cmdViolinScaling.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmdViolinScaling.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdViolinScaling.FormattingEnabled = True
        Me.cmdViolinScaling.Location = New System.Drawing.Point(155, 21)
        Me.cmdViolinScaling.Name = "cmdViolinScaling"
        Me.cmdViolinScaling.Size = New System.Drawing.Size(200, 24)
        Me.cmdViolinScaling.TabIndex = 9
        '
        'lblViolinScaling
        '
        Me.lblViolinScaling.AutoSize = True
        Me.lblViolinScaling.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinScaling.Location = New System.Drawing.Point(6, 25)
        Me.lblViolinScaling.Name = "lblViolinScaling"
        Me.lblViolinScaling.Size = New System.Drawing.Size(89, 16)
        Me.lblViolinScaling.TabIndex = 8
        Me.lblViolinScaling.Text = "Violin scaling:"
        '
        'grpViolinDensity
        '
        Me.grpViolinDensity.Controls.Add(Me.nudViolinDensityPoints)
        Me.grpViolinDensity.Controls.Add(Me.lblViolinDensityPoints)
        Me.grpViolinDensity.Controls.Add(Me.nudViolinBandwidthAdjustment)
        Me.grpViolinDensity.Controls.Add(Me.lblViolinBandwidthAdjustment)
        Me.grpViolinDensity.Controls.Add(Me.cmbViolinBandwidth)
        Me.grpViolinDensity.Controls.Add(Me.lblViolinBandwidth)
        Me.grpViolinDensity.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpViolinDensity.Location = New System.Drawing.Point(3, 3)
        Me.grpViolinDensity.Name = "grpViolinDensity"
        Me.grpViolinDensity.Size = New System.Drawing.Size(446, 77)
        Me.grpViolinDensity.TabIndex = 7
        Me.grpViolinDensity.TabStop = False
        Me.grpViolinDensity.Text = "Density"
        '
        'nudViolinDensityPoints
        '
        Me.nudViolinDensityPoints.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudViolinDensityPoints.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudViolinDensityPoints.Location = New System.Drawing.Point(377, 46)
        Me.nudViolinDensityPoints.Maximum = New Decimal(New Integer() {1000, 0, 0, 0})
        Me.nudViolinDensityPoints.Minimum = New Decimal(New Integer() {32, 0, 0, 0})
        Me.nudViolinDensityPoints.Name = "nudViolinDensityPoints"
        Me.nudViolinDensityPoints.Size = New System.Drawing.Size(54, 22)
        Me.nudViolinDensityPoints.TabIndex = 15
        Me.nudViolinDensityPoints.Value = New Decimal(New Integer() {128, 0, 0, 0})
        '
        'lblViolinDensityPoints
        '
        Me.lblViolinDensityPoints.AutoSize = True
        Me.lblViolinDensityPoints.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinDensityPoints.Location = New System.Drawing.Point(261, 48)
        Me.lblViolinDensityPoints.Name = "lblViolinDensityPoints"
        Me.lblViolinDensityPoints.Size = New System.Drawing.Size(94, 16)
        Me.lblViolinDensityPoints.TabIndex = 14
        Me.lblViolinDensityPoints.Text = "Density points:"
        '
        'nudViolinBandwidthAdjustment
        '
        Me.nudViolinBandwidthAdjustment.DecimalPlaces = 2
        Me.nudViolinBandwidthAdjustment.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudViolinBandwidthAdjustment.Increment = New Decimal(New Integer() {1, 0, 0, 65536})
        Me.nudViolinBandwidthAdjustment.Location = New System.Drawing.Point(155, 44)
        Me.nudViolinBandwidthAdjustment.Name = "nudViolinBandwidthAdjustment"
        Me.nudViolinBandwidthAdjustment.Size = New System.Drawing.Size(54, 22)
        Me.nudViolinBandwidthAdjustment.TabIndex = 13
        Me.nudViolinBandwidthAdjustment.Value = New Decimal(New Integer() {1, 0, 0, 0})
        '
        'lblViolinBandwidthAdjustment
        '
        Me.lblViolinBandwidthAdjustment.AutoSize = True
        Me.lblViolinBandwidthAdjustment.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinBandwidthAdjustment.Location = New System.Drawing.Point(8, 46)
        Me.lblViolinBandwidthAdjustment.Name = "lblViolinBandwidthAdjustment"
        Me.lblViolinBandwidthAdjustment.Size = New System.Drawing.Size(141, 16)
        Me.lblViolinBandwidthAdjustment.TabIndex = 12
        Me.lblViolinBandwidthAdjustment.Text = "Bandwidth Adjustment:"
        '
        'cmbViolinBandwidth
        '
        Me.cmbViolinBandwidth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbViolinBandwidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbViolinBandwidth.FormattingEnabled = True
        Me.cmbViolinBandwidth.Location = New System.Drawing.Point(155, 16)
        Me.cmbViolinBandwidth.Name = "cmbViolinBandwidth"
        Me.cmbViolinBandwidth.Size = New System.Drawing.Size(200, 24)
        Me.cmbViolinBandwidth.TabIndex = 11
        '
        'lblViolinBandwidth
        '
        Me.lblViolinBandwidth.AutoSize = True
        Me.lblViolinBandwidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinBandwidth.Location = New System.Drawing.Point(8, 19)
        Me.lblViolinBandwidth.Name = "lblViolinBandwidth"
        Me.lblViolinBandwidth.Size = New System.Drawing.Size(72, 16)
        Me.lblViolinBandwidth.TabIndex = 10
        Me.lblViolinBandwidth.Text = "Bandwidth:"
        '
        'grpAppearnceViolin
        '
        Me.grpAppearnceViolin.Controls.Add(Me.nudViolinChartHeight)
        Me.grpAppearnceViolin.Controls.Add(Me.lblViolinChartHeight)
        Me.grpAppearnceViolin.Controls.Add(Me.nudViolinChartWidth)
        Me.grpAppearnceViolin.Controls.Add(Me.lblViolinChartWidth)
        Me.grpAppearnceViolin.Controls.Add(Me.cbViolinHorizontalGridlines)
        Me.grpAppearnceViolin.Controls.Add(Me.cbViolinOutline)
        Me.grpAppearnceViolin.Controls.Add(Me.cmbViolinPalette)
        Me.grpAppearnceViolin.Controls.Add(Me.lblViolinPalette)
        Me.grpAppearnceViolin.Controls.Add(Me.nudViolinFillTransparency)
        Me.grpAppearnceViolin.Controls.Add(Me.lblViolinFillTransparency)
        Me.grpAppearnceViolin.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpAppearnceViolin.Location = New System.Drawing.Point(3, 208)
        Me.grpAppearnceViolin.Name = "grpAppearnceViolin"
        Me.grpAppearnceViolin.Size = New System.Drawing.Size(446, 120)
        Me.grpAppearnceViolin.TabIndex = 6
        Me.grpAppearnceViolin.TabStop = False
        Me.grpAppearnceViolin.Text = "Appearance"
        '
        'nudViolinChartHeight
        '
        Me.nudViolinChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudViolinChartHeight.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudViolinChartHeight.Location = New System.Drawing.Point(155, 89)
        Me.nudViolinChartHeight.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudViolinChartHeight.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudViolinChartHeight.Name = "nudViolinChartHeight"
        Me.nudViolinChartHeight.Size = New System.Drawing.Size(78, 22)
        Me.nudViolinChartHeight.TabIndex = 15
        Me.nudViolinChartHeight.Value = New Decimal(New Integer() {440, 0, 0, 0})
        '
        'lblViolinChartHeight
        '
        Me.lblViolinChartHeight.AutoSize = True
        Me.lblViolinChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinChartHeight.Location = New System.Drawing.Point(37, 91)
        Me.lblViolinChartHeight.Name = "lblViolinChartHeight"
        Me.lblViolinChartHeight.Size = New System.Drawing.Size(83, 16)
        Me.lblViolinChartHeight.TabIndex = 14
        Me.lblViolinChartHeight.Text = "Chart Height:"
        '
        'nudViolinChartWidth
        '
        Me.nudViolinChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudViolinChartWidth.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudViolinChartWidth.Location = New System.Drawing.Point(155, 66)
        Me.nudViolinChartWidth.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudViolinChartWidth.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudViolinChartWidth.Name = "nudViolinChartWidth"
        Me.nudViolinChartWidth.Size = New System.Drawing.Size(78, 22)
        Me.nudViolinChartWidth.TabIndex = 13
        Me.nudViolinChartWidth.Value = New Decimal(New Integer() {720, 0, 0, 0})
        '
        'lblViolinChartWidth
        '
        Me.lblViolinChartWidth.AutoSize = True
        Me.lblViolinChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinChartWidth.Location = New System.Drawing.Point(42, 68)
        Me.lblViolinChartWidth.Name = "lblViolinChartWidth"
        Me.lblViolinChartWidth.Size = New System.Drawing.Size(78, 16)
        Me.lblViolinChartWidth.TabIndex = 12
        Me.lblViolinChartWidth.Text = "Chart Width:"
        '
        'cbViolinHorizontalGridlines
        '
        Me.cbViolinHorizontalGridlines.AutoSize = True
        Me.cbViolinHorizontalGridlines.Checked = True
        Me.cbViolinHorizontalGridlines.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cbViolinHorizontalGridlines.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinHorizontalGridlines.Location = New System.Drawing.Point(286, 45)
        Me.cbViolinHorizontalGridlines.Name = "cbViolinHorizontalGridlines"
        Me.cbViolinHorizontalGridlines.Size = New System.Drawing.Size(145, 20)
        Me.cbViolinHorizontalGridlines.TabIndex = 11
        Me.cbViolinHorizontalGridlines.Text = "Horizontal Gridlines"
        Me.cbViolinHorizontalGridlines.UseVisualStyleBackColor = True
        '
        'cbViolinOutline
        '
        Me.cbViolinOutline.AutoSize = True
        Me.cbViolinOutline.Checked = True
        Me.cbViolinOutline.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cbViolinOutline.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbViolinOutline.Location = New System.Drawing.Point(286, 71)
        Me.cbViolinOutline.Name = "cbViolinOutline"
        Me.cbViolinOutline.Size = New System.Drawing.Size(70, 20)
        Me.cbViolinOutline.TabIndex = 10
        Me.cbViolinOutline.Text = "Outline"
        Me.cbViolinOutline.UseVisualStyleBackColor = True
        '
        'cmbViolinPalette
        '
        Me.cmbViolinPalette.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbViolinPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbViolinPalette.FormattingEnabled = True
        Me.cmbViolinPalette.Location = New System.Drawing.Point(155, 16)
        Me.cmbViolinPalette.Name = "cmbViolinPalette"
        Me.cmbViolinPalette.Size = New System.Drawing.Size(200, 24)
        Me.cmbViolinPalette.TabIndex = 9
        '
        'lblViolinPalette
        '
        Me.lblViolinPalette.AutoSize = True
        Me.lblViolinPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinPalette.Location = New System.Drawing.Point(6, 20)
        Me.lblViolinPalette.Name = "lblViolinPalette"
        Me.lblViolinPalette.Size = New System.Drawing.Size(124, 16)
        Me.lblViolinPalette.TabIndex = 8
        Me.lblViolinPalette.Text = "Group color palette:"
        '
        'nudViolinFillTransparency
        '
        Me.nudViolinFillTransparency.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudViolinFillTransparency.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudViolinFillTransparency.Location = New System.Drawing.Point(155, 43)
        Me.nudViolinFillTransparency.Name = "nudViolinFillTransparency"
        Me.nudViolinFillTransparency.Size = New System.Drawing.Size(78, 22)
        Me.nudViolinFillTransparency.TabIndex = 7
        Me.nudViolinFillTransparency.Value = New Decimal(New Integer() {20, 0, 0, 0})
        '
        'lblViolinFillTransparency
        '
        Me.lblViolinFillTransparency.AutoSize = True
        Me.lblViolinFillTransparency.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblViolinFillTransparency.Location = New System.Drawing.Point(6, 45)
        Me.lblViolinFillTransparency.Name = "lblViolinFillTransparency"
        Me.lblViolinFillTransparency.Size = New System.Drawing.Size(114, 16)
        Me.lblViolinFillTransparency.TabIndex = 6
        Me.lblViolinFillTransparency.Text = "Fill Transparency:"
        '
        'TabPage_OptionsBoxPlot
        '
        Me.TabPage_OptionsBoxPlot.Controls.Add(Me.grpBoxDisplay)
        Me.TabPage_OptionsBoxPlot.Controls.Add(Me.ckDescriptiveStatistics_Box)
        Me.TabPage_OptionsBoxPlot.Controls.Add(Me.grpAppearnceBox)
        Me.TabPage_OptionsBoxPlot.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_OptionsBoxPlot.Name = "TabPage_OptionsBoxPlot"
        Me.TabPage_OptionsBoxPlot.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_OptionsBoxPlot.TabIndex = 10
        Me.TabPage_OptionsBoxPlot.Text = "Options"
        Me.TabPage_OptionsBoxPlot.UseVisualStyleBackColor = True
        '
        'grpBoxDisplay
        '
        Me.grpBoxDisplay.Controls.Add(Me.ckBoxConnectMeans)
        Me.grpBoxDisplay.Controls.Add(Me.cmdBoxIndividualObs)
        Me.grpBoxDisplay.Controls.Add(Me.cmdBoxMean)
        Me.grpBoxDisplay.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpBoxDisplay.Location = New System.Drawing.Point(3, 13)
        Me.grpBoxDisplay.Name = "grpBoxDisplay"
        Me.grpBoxDisplay.Size = New System.Drawing.Size(446, 80)
        Me.grpBoxDisplay.TabIndex = 13
        Me.grpBoxDisplay.TabStop = False
        Me.grpBoxDisplay.Text = "Display"
        '
        'ckBoxConnectMeans
        '
        Me.ckBoxConnectMeans.AutoSize = True
        Me.ckBoxConnectMeans.Checked = True
        Me.ckBoxConnectMeans.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckBoxConnectMeans.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckBoxConnectMeans.Location = New System.Drawing.Point(88, 21)
        Me.ckBoxConnectMeans.Name = "ckBoxConnectMeans"
        Me.ckBoxConnectMeans.Size = New System.Drawing.Size(122, 20)
        Me.ckBoxConnectMeans.TabIndex = 14
        Me.ckBoxConnectMeans.Text = "Connect means"
        Me.ckBoxConnectMeans.UseVisualStyleBackColor = True
        '
        'cmdBoxIndividualObs
        '
        Me.cmdBoxIndividualObs.AutoSize = True
        Me.cmdBoxIndividualObs.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdBoxIndividualObs.Location = New System.Drawing.Point(9, 47)
        Me.cmdBoxIndividualObs.Name = "cmdBoxIndividualObs"
        Me.cmdBoxIndividualObs.Size = New System.Drawing.Size(167, 20)
        Me.cmdBoxIndividualObs.TabIndex = 13
        Me.cmdBoxIndividualObs.Text = "Individual observations"
        Me.cmdBoxIndividualObs.UseVisualStyleBackColor = True
        '
        'cmdBoxMean
        '
        Me.cmdBoxMean.AutoSize = True
        Me.cmdBoxMean.Checked = True
        Me.cmdBoxMean.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cmdBoxMean.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmdBoxMean.Location = New System.Drawing.Point(9, 21)
        Me.cmdBoxMean.Name = "cmdBoxMean"
        Me.cmdBoxMean.Size = New System.Drawing.Size(63, 20)
        Me.cmdBoxMean.TabIndex = 12
        Me.cmdBoxMean.Text = "Mean"
        Me.cmdBoxMean.UseVisualStyleBackColor = True
        '
        'ckDescriptiveStatistics_Box
        '
        Me.ckDescriptiveStatistics_Box.AutoSize = True
        Me.ckDescriptiveStatistics_Box.Checked = True
        Me.ckDescriptiveStatistics_Box.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDescriptiveStatistics_Box.Location = New System.Drawing.Point(12, 99)
        Me.ckDescriptiveStatistics_Box.Name = "ckDescriptiveStatistics_Box"
        Me.ckDescriptiveStatistics_Box.Size = New System.Drawing.Size(177, 20)
        Me.ckDescriptiveStatistics_Box.TabIndex = 9
        Me.ckDescriptiveStatistics_Box.Text = "Full Descriptive Statistics"
        Me.ckDescriptiveStatistics_Box.UseVisualStyleBackColor = True
        '
        'grpAppearnceBox
        '
        Me.grpAppearnceBox.Controls.Add(Me.nudBoxChartHeight)
        Me.grpAppearnceBox.Controls.Add(Me.lblBoxChartHeight)
        Me.grpAppearnceBox.Controls.Add(Me.nudBoxChartWidth)
        Me.grpAppearnceBox.Controls.Add(Me.lblBoxChartWidth)
        Me.grpAppearnceBox.Controls.Add(Me.cbBoxHorizontalGridlines)
        Me.grpAppearnceBox.Controls.Add(Me.cbBoxOutline)
        Me.grpAppearnceBox.Controls.Add(Me.cmbBoxPalette)
        Me.grpAppearnceBox.Controls.Add(Me.lblBoxPalette)
        Me.grpAppearnceBox.Controls.Add(Me.nudBoxFillTransparency)
        Me.grpAppearnceBox.Controls.Add(Me.lblBoxFillTransparency)
        Me.grpAppearnceBox.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpAppearnceBox.Location = New System.Drawing.Point(3, 125)
        Me.grpAppearnceBox.Name = "grpAppearnceBox"
        Me.grpAppearnceBox.Size = New System.Drawing.Size(446, 141)
        Me.grpAppearnceBox.TabIndex = 7
        Me.grpAppearnceBox.TabStop = False
        Me.grpAppearnceBox.Text = "Appearance"
        '
        'nudBoxChartHeight
        '
        Me.nudBoxChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudBoxChartHeight.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudBoxChartHeight.Location = New System.Drawing.Point(155, 110)
        Me.nudBoxChartHeight.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudBoxChartHeight.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudBoxChartHeight.Name = "nudBoxChartHeight"
        Me.nudBoxChartHeight.Size = New System.Drawing.Size(78, 22)
        Me.nudBoxChartHeight.TabIndex = 15
        Me.nudBoxChartHeight.Value = New Decimal(New Integer() {440, 0, 0, 0})
        '
        'lblBoxChartHeight
        '
        Me.lblBoxChartHeight.AutoSize = True
        Me.lblBoxChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblBoxChartHeight.Location = New System.Drawing.Point(37, 112)
        Me.lblBoxChartHeight.Name = "lblBoxChartHeight"
        Me.lblBoxChartHeight.Size = New System.Drawing.Size(83, 16)
        Me.lblBoxChartHeight.TabIndex = 14
        Me.lblBoxChartHeight.Text = "Chart Height:"
        '
        'nudBoxChartWidth
        '
        Me.nudBoxChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudBoxChartWidth.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudBoxChartWidth.Location = New System.Drawing.Point(155, 82)
        Me.nudBoxChartWidth.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudBoxChartWidth.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudBoxChartWidth.Name = "nudBoxChartWidth"
        Me.nudBoxChartWidth.Size = New System.Drawing.Size(78, 22)
        Me.nudBoxChartWidth.TabIndex = 13
        Me.nudBoxChartWidth.Value = New Decimal(New Integer() {720, 0, 0, 0})
        '
        'lblBoxChartWidth
        '
        Me.lblBoxChartWidth.AutoSize = True
        Me.lblBoxChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblBoxChartWidth.Location = New System.Drawing.Point(42, 84)
        Me.lblBoxChartWidth.Name = "lblBoxChartWidth"
        Me.lblBoxChartWidth.Size = New System.Drawing.Size(78, 16)
        Me.lblBoxChartWidth.TabIndex = 12
        Me.lblBoxChartWidth.Text = "Chart Width:"
        '
        'cbBoxHorizontalGridlines
        '
        Me.cbBoxHorizontalGridlines.AutoSize = True
        Me.cbBoxHorizontalGridlines.Checked = True
        Me.cbBoxHorizontalGridlines.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cbBoxHorizontalGridlines.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbBoxHorizontalGridlines.Location = New System.Drawing.Point(286, 57)
        Me.cbBoxHorizontalGridlines.Name = "cbBoxHorizontalGridlines"
        Me.cbBoxHorizontalGridlines.Size = New System.Drawing.Size(145, 20)
        Me.cbBoxHorizontalGridlines.TabIndex = 11
        Me.cbBoxHorizontalGridlines.Text = "Horizontal Gridlines"
        Me.cbBoxHorizontalGridlines.UseVisualStyleBackColor = True
        '
        'cbBoxOutline
        '
        Me.cbBoxOutline.AutoSize = True
        Me.cbBoxOutline.Checked = True
        Me.cbBoxOutline.CheckState = System.Windows.Forms.CheckState.Checked
        Me.cbBoxOutline.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cbBoxOutline.Location = New System.Drawing.Point(286, 83)
        Me.cbBoxOutline.Name = "cbBoxOutline"
        Me.cbBoxOutline.Size = New System.Drawing.Size(70, 20)
        Me.cbBoxOutline.TabIndex = 10
        Me.cbBoxOutline.Text = "Outline"
        Me.cbBoxOutline.UseVisualStyleBackColor = True
        '
        'cmbBoxPalette
        '
        Me.cmbBoxPalette.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbBoxPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbBoxPalette.FormattingEnabled = True
        Me.cmbBoxPalette.Location = New System.Drawing.Point(155, 21)
        Me.cmbBoxPalette.Name = "cmbBoxPalette"
        Me.cmbBoxPalette.Size = New System.Drawing.Size(200, 24)
        Me.cmbBoxPalette.TabIndex = 9
        '
        'lblBoxPalette
        '
        Me.lblBoxPalette.AutoSize = True
        Me.lblBoxPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblBoxPalette.Location = New System.Drawing.Point(6, 25)
        Me.lblBoxPalette.Name = "lblBoxPalette"
        Me.lblBoxPalette.Size = New System.Drawing.Size(124, 16)
        Me.lblBoxPalette.TabIndex = 8
        Me.lblBoxPalette.Text = "Group color palette:"
        '
        'nudBoxFillTransparency
        '
        Me.nudBoxFillTransparency.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudBoxFillTransparency.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudBoxFillTransparency.Location = New System.Drawing.Point(155, 55)
        Me.nudBoxFillTransparency.Name = "nudBoxFillTransparency"
        Me.nudBoxFillTransparency.Size = New System.Drawing.Size(78, 22)
        Me.nudBoxFillTransparency.TabIndex = 7
        Me.nudBoxFillTransparency.Value = New Decimal(New Integer() {20, 0, 0, 0})
        '
        'lblBoxFillTransparency
        '
        Me.lblBoxFillTransparency.AutoSize = True
        Me.lblBoxFillTransparency.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblBoxFillTransparency.Location = New System.Drawing.Point(6, 57)
        Me.lblBoxFillTransparency.Name = "lblBoxFillTransparency"
        Me.lblBoxFillTransparency.Size = New System.Drawing.Size(114, 16)
        Me.lblBoxFillTransparency.TabIndex = 6
        Me.lblBoxFillTransparency.Text = "Fill Transparency:"
        '
        'TabPage_CDFplot
        '
        Me.TabPage_CDFplot.Controls.Add(Me.grpCDFReference)
        Me.TabPage_CDFplot.Controls.Add(Me.grpCDFPlot)
        Me.TabPage_CDFplot.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_CDFplot.Name = "TabPage_CDFplot"
        Me.TabPage_CDFplot.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_CDFplot.TabIndex = 11
        Me.TabPage_CDFplot.Text = "Options"
        Me.TabPage_CDFplot.UseVisualStyleBackColor = True
        '
        'grpCDFReference
        '
        Me.grpCDFReference.Controls.Add(Me.ckCDFExtendEmpirical)
        Me.grpCDFReference.Controls.Add(Me.ckCDFPercentileLabels)
        Me.grpCDFReference.Controls.Add(Me.txtCDFPercentiles)
        Me.grpCDFReference.Controls.Add(Me.lblCDFPercentiles)
        Me.grpCDFReference.Controls.Add(Me.ckCDFPercentileLines)
        Me.grpCDFReference.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCDFReference.Location = New System.Drawing.Point(3, 153)
        Me.grpCDFReference.Name = "grpCDFReference"
        Me.grpCDFReference.Size = New System.Drawing.Size(446, 151)
        Me.grpCDFReference.TabIndex = 23
        Me.grpCDFReference.TabStop = False
        Me.grpCDFReference.Text = "Reference lines"
        '
        'ckCDFExtendEmpirical
        '
        Me.ckCDFExtendEmpirical.AutoSize = True
        Me.ckCDFExtendEmpirical.Checked = True
        Me.ckCDFExtendEmpirical.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCDFExtendEmpirical.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFExtendEmpirical.Location = New System.Drawing.Point(6, 114)
        Me.ckCDFExtendEmpirical.Name = "ckCDFExtendEmpirical"
        Me.ckCDFExtendEmpirical.Size = New System.Drawing.Size(198, 20)
        Me.ckCDFExtendEmpirical.TabIndex = 18
        Me.ckCDFExtendEmpirical.Text = "Extend ECDF to axis bounds"
        Me.ckCDFExtendEmpirical.UseVisualStyleBackColor = True
        '
        'ckCDFPercentileLabels
        '
        Me.ckCDFPercentileLabels.AutoSize = True
        Me.ckCDFPercentileLabels.Checked = True
        Me.ckCDFPercentileLabels.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCDFPercentileLabels.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFPercentileLabels.Location = New System.Drawing.Point(6, 88)
        Me.ckCDFPercentileLabels.Name = "ckCDFPercentileLabels"
        Me.ckCDFPercentileLabels.Size = New System.Drawing.Size(164, 20)
        Me.ckCDFPercentileLabels.TabIndex = 17
        Me.ckCDFPercentileLabels.Text = "Show percentile labels"
        Me.ckCDFPercentileLabels.UseVisualStyleBackColor = True
        '
        'txtCDFPercentiles
        '
        Me.txtCDFPercentiles.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.txtCDFPercentiles.Location = New System.Drawing.Point(157, 51)
        Me.txtCDFPercentiles.Name = "txtCDFPercentiles"
        Me.txtCDFPercentiles.Size = New System.Drawing.Size(237, 22)
        Me.txtCDFPercentiles.TabIndex = 16
        Me.txtCDFPercentiles.Text = "25; 50; 75"
        '
        'lblCDFPercentiles
        '
        Me.lblCDFPercentiles.AutoSize = True
        Me.lblCDFPercentiles.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFPercentiles.Location = New System.Drawing.Point(8, 54)
        Me.lblCDFPercentiles.Name = "lblCDFPercentiles"
        Me.lblCDFPercentiles.Size = New System.Drawing.Size(100, 16)
        Me.lblCDFPercentiles.TabIndex = 15
        Me.lblCDFPercentiles.Text = "Percentiles (%):"
        '
        'ckCDFPercentileLines
        '
        Me.ckCDFPercentileLines.AutoSize = True
        Me.ckCDFPercentileLines.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFPercentileLines.Location = New System.Drawing.Point(6, 25)
        Me.ckCDFPercentileLines.Name = "ckCDFPercentileLines"
        Me.ckCDFPercentileLines.Size = New System.Drawing.Size(215, 20)
        Me.ckCDFPercentileLines.TabIndex = 13
        Me.ckCDFPercentileLines.Text = "Show percentile reference lines"
        Me.ckCDFPercentileLines.UseVisualStyleBackColor = True
        '
        'grpCDFPlot
        '
        Me.grpCDFPlot.Controls.Add(Me.cmbCDFEmpiricalMethod)
        Me.grpCDFPlot.Controls.Add(Me.lblCDFEmpiricalMethod)
        Me.grpCDFPlot.Controls.Add(Me.cmbCDFYScale)
        Me.grpCDFPlot.Controls.Add(Me.lblCDFYScale)
        Me.grpCDFPlot.Controls.Add(Me.cmbCDFDistribution)
        Me.grpCDFPlot.Controls.Add(Me.lblCDFDistribution)
        Me.grpCDFPlot.Controls.Add(Me.cmbCDFPlotType)
        Me.grpCDFPlot.Controls.Add(Me.lblCDFPlotType)
        Me.grpCDFPlot.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCDFPlot.Location = New System.Drawing.Point(3, 3)
        Me.grpCDFPlot.Name = "grpCDFPlot"
        Me.grpCDFPlot.Size = New System.Drawing.Size(446, 144)
        Me.grpCDFPlot.TabIndex = 14
        Me.grpCDFPlot.TabStop = False
        Me.grpCDFPlot.Text = "Plot"
        '
        'cmbCDFEmpiricalMethod
        '
        Me.cmbCDFEmpiricalMethod.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFEmpiricalMethod.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFEmpiricalMethod.FormattingEnabled = True
        Me.cmbCDFEmpiricalMethod.Location = New System.Drawing.Point(157, 111)
        Me.cmbCDFEmpiricalMethod.Name = "cmbCDFEmpiricalMethod"
        Me.cmbCDFEmpiricalMethod.Size = New System.Drawing.Size(237, 24)
        Me.cmbCDFEmpiricalMethod.TabIndex = 22
        '
        'lblCDFEmpiricalMethod
        '
        Me.lblCDFEmpiricalMethod.AutoSize = True
        Me.lblCDFEmpiricalMethod.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFEmpiricalMethod.Location = New System.Drawing.Point(8, 115)
        Me.lblCDFEmpiricalMethod.Name = "lblCDFEmpiricalMethod"
        Me.lblCDFEmpiricalMethod.Size = New System.Drawing.Size(114, 16)
        Me.lblCDFEmpiricalMethod.TabIndex = 21
        Me.lblCDFEmpiricalMethod.Text = "Empirical method:"
        '
        'cmbCDFYScale
        '
        Me.cmbCDFYScale.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFYScale.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFYScale.FormattingEnabled = True
        Me.cmbCDFYScale.Location = New System.Drawing.Point(157, 81)
        Me.cmbCDFYScale.Name = "cmbCDFYScale"
        Me.cmbCDFYScale.Size = New System.Drawing.Size(237, 24)
        Me.cmbCDFYScale.TabIndex = 20
        '
        'lblCDFYScale
        '
        Me.lblCDFYScale.AutoSize = True
        Me.lblCDFYScale.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFYScale.Location = New System.Drawing.Point(8, 85)
        Me.lblCDFYScale.Name = "lblCDFYScale"
        Me.lblCDFYScale.Size = New System.Drawing.Size(55, 16)
        Me.lblCDFYScale.TabIndex = 19
        Me.lblCDFYScale.Text = "Y scale:"
        '
        'cmbCDFDistribution
        '
        Me.cmbCDFDistribution.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFDistribution.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFDistribution.FormattingEnabled = True
        Me.cmbCDFDistribution.Location = New System.Drawing.Point(157, 51)
        Me.cmbCDFDistribution.Name = "cmbCDFDistribution"
        Me.cmbCDFDistribution.Size = New System.Drawing.Size(237, 24)
        Me.cmbCDFDistribution.TabIndex = 18
        '
        'lblCDFDistribution
        '
        Me.lblCDFDistribution.AutoSize = True
        Me.lblCDFDistribution.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFDistribution.Location = New System.Drawing.Point(8, 55)
        Me.lblCDFDistribution.Name = "lblCDFDistribution"
        Me.lblCDFDistribution.Size = New System.Drawing.Size(76, 16)
        Me.lblCDFDistribution.TabIndex = 17
        Me.lblCDFDistribution.Text = "Distribution:"
        '
        'cmbCDFPlotType
        '
        Me.cmbCDFPlotType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFPlotType.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFPlotType.FormattingEnabled = True
        Me.cmbCDFPlotType.Location = New System.Drawing.Point(157, 21)
        Me.cmbCDFPlotType.Name = "cmbCDFPlotType"
        Me.cmbCDFPlotType.Size = New System.Drawing.Size(237, 24)
        Me.cmbCDFPlotType.TabIndex = 16
        '
        'lblCDFPlotType
        '
        Me.lblCDFPlotType.AutoSize = True
        Me.lblCDFPlotType.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFPlotType.Location = New System.Drawing.Point(8, 25)
        Me.lblCDFPlotType.Name = "lblCDFPlotType"
        Me.lblCDFPlotType.Size = New System.Drawing.Size(62, 16)
        Me.lblCDFPlotType.TabIndex = 15
        Me.lblCDFPlotType.Text = "Plot type:"
        '
        'TabPage_CDFplotAppearance
        '
        Me.TabPage_CDFplotAppearance.Controls.Add(Me.grpCDFAppearance)
        Me.TabPage_CDFplotAppearance.Location = New System.Drawing.Point(4, 25)
        Me.TabPage_CDFplotAppearance.Name = "TabPage_CDFplotAppearance"
        Me.TabPage_CDFplotAppearance.Size = New System.Drawing.Size(458, 335)
        Me.TabPage_CDFplotAppearance.TabIndex = 12
        Me.TabPage_CDFplotAppearance.Text = "Appearance"
        Me.TabPage_CDFplotAppearance.UseVisualStyleBackColor = True
        '
        'grpCDFAppearance
        '
        Me.grpCDFAppearance.Controls.Add(Me.cmbCDFLegendMode)
        Me.grpCDFAppearance.Controls.Add(Me.lblCDFLegendMode)
        Me.grpCDFAppearance.Controls.Add(Me.ckCDFShowLegend)
        Me.grpCDFAppearance.Controls.Add(Me.optCDFSeparate)
        Me.grpCDFAppearance.Controls.Add(Me.optCDFOverlay)
        Me.grpCDFAppearance.Controls.Add(Me.nudCDFChartHeight)
        Me.grpCDFAppearance.Controls.Add(Me.lblCDFChartHeight)
        Me.grpCDFAppearance.Controls.Add(Me.nudCDFChartWidth)
        Me.grpCDFAppearance.Controls.Add(Me.lblCDFChartWidth)
        Me.grpCDFAppearance.Controls.Add(Me.ckCDFHorizontalGridlines)
        Me.grpCDFAppearance.Controls.Add(Me.ckCDFVerticalGridlines)
        Me.grpCDFAppearance.Controls.Add(Me.cmbCDFPalette)
        Me.grpCDFAppearance.Controls.Add(Me.lblCDFPalette)
        Me.grpCDFAppearance.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.grpCDFAppearance.Location = New System.Drawing.Point(5, 3)
        Me.grpCDFAppearance.Name = "grpCDFAppearance"
        Me.grpCDFAppearance.Size = New System.Drawing.Size(446, 245)
        Me.grpCDFAppearance.TabIndex = 8
        Me.grpCDFAppearance.TabStop = False
        Me.grpCDFAppearance.Text = "Appearance"
        '
        'cmbCDFLegendMode
        '
        Me.cmbCDFLegendMode.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFLegendMode.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFLegendMode.FormattingEnabled = True
        Me.cmbCDFLegendMode.Location = New System.Drawing.Point(155, 88)
        Me.cmbCDFLegendMode.Name = "cmbCDFLegendMode"
        Me.cmbCDFLegendMode.Size = New System.Drawing.Size(200, 24)
        Me.cmbCDFLegendMode.TabIndex = 20
        '
        'lblCDFLegendMode
        '
        Me.lblCDFLegendMode.AutoSize = True
        Me.lblCDFLegendMode.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFLegendMode.Location = New System.Drawing.Point(6, 92)
        Me.lblCDFLegendMode.Name = "lblCDFLegendMode"
        Me.lblCDFLegendMode.Size = New System.Drawing.Size(99, 16)
        Me.lblCDFLegendMode.TabIndex = 19
        Me.lblCDFLegendMode.Text = "Legend entries:"
        '
        'ckCDFShowLegend
        '
        Me.ckCDFShowLegend.AutoSize = True
        Me.ckCDFShowLegend.Checked = True
        Me.ckCDFShowLegend.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCDFShowLegend.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFShowLegend.Location = New System.Drawing.Point(9, 59)
        Me.ckCDFShowLegend.Name = "ckCDFShowLegend"
        Me.ckCDFShowLegend.Size = New System.Drawing.Size(107, 20)
        Me.ckCDFShowLegend.TabIndex = 18
        Me.ckCDFShowLegend.Text = "Show legend"
        Me.ckCDFShowLegend.UseVisualStyleBackColor = True
        '
        'optCDFSeparate
        '
        Me.optCDFSeparate.AutoSize = True
        Me.optCDFSeparate.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCDFSeparate.Location = New System.Drawing.Point(213, 21)
        Me.optCDFSeparate.Name = "optCDFSeparate"
        Me.optCDFSeparate.Size = New System.Drawing.Size(123, 20)
        Me.optCDFSeparate.TabIndex = 17
        Me.optCDFSeparate.Text = "Separate charts"
        Me.optCDFSeparate.UseVisualStyleBackColor = True
        '
        'optCDFOverlay
        '
        Me.optCDFOverlay.AutoSize = True
        Me.optCDFOverlay.Checked = True
        Me.optCDFOverlay.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.optCDFOverlay.Location = New System.Drawing.Point(28, 21)
        Me.optCDFOverlay.Name = "optCDFOverlay"
        Me.optCDFOverlay.Size = New System.Drawing.Size(130, 20)
        Me.optCDFOverlay.TabIndex = 16
        Me.optCDFOverlay.TabStop = True
        Me.optCDFOverlay.Text = "Overlay samples"
        Me.optCDFOverlay.UseVisualStyleBackColor = True
        '
        'nudCDFChartHeight
        '
        Me.nudCDFChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudCDFChartHeight.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudCDFChartHeight.Location = New System.Drawing.Point(155, 209)
        Me.nudCDFChartHeight.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudCDFChartHeight.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudCDFChartHeight.Name = "nudCDFChartHeight"
        Me.nudCDFChartHeight.Size = New System.Drawing.Size(78, 22)
        Me.nudCDFChartHeight.TabIndex = 15
        Me.nudCDFChartHeight.Value = New Decimal(New Integer() {440, 0, 0, 0})
        '
        'lblCDFChartHeight
        '
        Me.lblCDFChartHeight.AutoSize = True
        Me.lblCDFChartHeight.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFChartHeight.Location = New System.Drawing.Point(37, 211)
        Me.lblCDFChartHeight.Name = "lblCDFChartHeight"
        Me.lblCDFChartHeight.Size = New System.Drawing.Size(83, 16)
        Me.lblCDFChartHeight.TabIndex = 14
        Me.lblCDFChartHeight.Text = "Chart Height:"
        '
        'nudCDFChartWidth
        '
        Me.nudCDFChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.nudCDFChartWidth.Increment = New Decimal(New Integer() {5, 0, 0, 0})
        Me.nudCDFChartWidth.Location = New System.Drawing.Point(155, 181)
        Me.nudCDFChartWidth.Maximum = New Decimal(New Integer() {5000, 0, 0, 0})
        Me.nudCDFChartWidth.Minimum = New Decimal(New Integer() {10, 0, 0, 0})
        Me.nudCDFChartWidth.Name = "nudCDFChartWidth"
        Me.nudCDFChartWidth.Size = New System.Drawing.Size(78, 22)
        Me.nudCDFChartWidth.TabIndex = 13
        Me.nudCDFChartWidth.Value = New Decimal(New Integer() {720, 0, 0, 0})
        '
        'lblCDFChartWidth
        '
        Me.lblCDFChartWidth.AutoSize = True
        Me.lblCDFChartWidth.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFChartWidth.Location = New System.Drawing.Point(42, 183)
        Me.lblCDFChartWidth.Name = "lblCDFChartWidth"
        Me.lblCDFChartWidth.Size = New System.Drawing.Size(78, 16)
        Me.lblCDFChartWidth.TabIndex = 12
        Me.lblCDFChartWidth.Text = "Chart Width:"
        '
        'ckCDFHorizontalGridlines
        '
        Me.ckCDFHorizontalGridlines.AutoSize = True
        Me.ckCDFHorizontalGridlines.Checked = True
        Me.ckCDFHorizontalGridlines.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckCDFHorizontalGridlines.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFHorizontalGridlines.Location = New System.Drawing.Point(9, 155)
        Me.ckCDFHorizontalGridlines.Name = "ckCDFHorizontalGridlines"
        Me.ckCDFHorizontalGridlines.Size = New System.Drawing.Size(145, 20)
        Me.ckCDFHorizontalGridlines.TabIndex = 11
        Me.ckCDFHorizontalGridlines.Text = "Horizontal Gridlines"
        Me.ckCDFHorizontalGridlines.UseVisualStyleBackColor = True
        '
        'ckCDFVerticalGridlines
        '
        Me.ckCDFVerticalGridlines.AutoSize = True
        Me.ckCDFVerticalGridlines.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckCDFVerticalGridlines.Location = New System.Drawing.Point(217, 155)
        Me.ckCDFVerticalGridlines.Name = "ckCDFVerticalGridlines"
        Me.ckCDFVerticalGridlines.Size = New System.Drawing.Size(130, 20)
        Me.ckCDFVerticalGridlines.TabIndex = 10
        Me.ckCDFVerticalGridlines.Text = "Vertical Gridlines"
        Me.ckCDFVerticalGridlines.UseVisualStyleBackColor = True
        '
        'cmbCDFPalette
        '
        Me.cmbCDFPalette.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbCDFPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbCDFPalette.FormattingEnabled = True
        Me.cmbCDFPalette.Location = New System.Drawing.Point(155, 118)
        Me.cmbCDFPalette.Name = "cmbCDFPalette"
        Me.cmbCDFPalette.Size = New System.Drawing.Size(200, 24)
        Me.cmbCDFPalette.TabIndex = 9
        '
        'lblCDFPalette
        '
        Me.lblCDFPalette.AutoSize = True
        Me.lblCDFPalette.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblCDFPalette.Location = New System.Drawing.Point(6, 122)
        Me.lblCDFPalette.Name = "lblCDFPalette"
        Me.lblCDFPalette.Size = New System.Drawing.Size(86, 16)
        Me.lblCDFPalette.TabIndex = 8
        Me.lblCDFPalette.Text = "Color palette:"
        '
        'progressBarExactCalc
        '
        Me.progressBarExactCalc.Location = New System.Drawing.Point(9, 376)
        Me.progressBarExactCalc.Name = "progressBarExactCalc"
        Me.progressBarExactCalc.Size = New System.Drawing.Size(279, 23)
        Me.progressBarExactCalc.TabIndex = 4
        '
        'ckDunnett
        '
        Me.ckDunnett.AutoSize = True
        Me.ckDunnett.Checked = True
        Me.ckDunnett.CheckState = System.Windows.Forms.CheckState.Checked
        Me.ckDunnett.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckDunnett.Location = New System.Drawing.Point(166, 53)
        Me.ckDunnett.Name = "ckDunnett"
        Me.ckDunnett.Size = New System.Drawing.Size(272, 20)
        Me.ckDunnett.TabIndex = 4
        Me.ckDunnett.Text = "Dunnett (multiple comparisons vs control)"
        Me.ckDunnett.UseVisualStyleBackColor = True
        '
        'cmbDunnettControl
        '
        Me.cmbDunnettControl.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbDunnettControl.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbDunnettControl.FormattingEnabled = True
        Me.cmbDunnettControl.Location = New System.Drawing.Point(13, 79)
        Me.cmbDunnettControl.Name = "cmbDunnettControl"
        Me.cmbDunnettControl.Size = New System.Drawing.Size(269, 24)
        Me.cmbDunnettControl.TabIndex = 11
        '
        'btDunnettChoices
        '
        Me.btDunnettChoices.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.btDunnettChoices.Location = New System.Drawing.Point(288, 79)
        Me.btDunnettChoices.Name = "btDunnettChoices"
        Me.btDunnettChoices.Size = New System.Drawing.Size(147, 23)
        Me.btDunnettChoices.TabIndex = 12
        Me.btDunnettChoices.Text = "Load control choices"
        Me.btDunnettChoices.UseVisualStyleBackColor = True
        '
        'ckHsuMcb
        '
        Me.ckHsuMcb.AutoSize = True
        Me.ckHsuMcb.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.ckHsuMcb.Location = New System.Drawing.Point(13, 113)
        Me.ckHsuMcb.Name = "ckHsuMcb"
        Me.ckHsuMcb.Size = New System.Drawing.Size(88, 20)
        Me.ckHsuMcb.TabIndex = 13
        Me.ckHsuMcb.Text = "Hsu MCB"
        Me.ckHsuMcb.AccessibleDescription = "Constrained multiple comparisons with the best, with automatic simultaneous bound chart"
        Me.ckHsuMcb.UseVisualStyleBackColor = True
        '
        'cmbHsuMcbBest
        '
        Me.cmbHsuMcbBest.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cmbHsuMcbBest.Enabled = False
        Me.cmbHsuMcbBest.Font = New System.Drawing.Font("Microsoft Sans Serif", 7.8!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.cmbHsuMcbBest.FormattingEnabled = True
        Me.cmbHsuMcbBest.Items.AddRange(New Object() {"Highest mean is best", "Lowest mean is best"})
        Me.cmbHsuMcbBest.Location = New System.Drawing.Point(166, 110)
        Me.cmbHsuMcbBest.Name = "cmbHsuMcbBest"
        Me.cmbHsuMcbBest.Size = New System.Drawing.Size(269, 24)
        Me.cmbHsuMcbBest.TabIndex = 14
        Me.cmbHsuMcbBest.AccessibleName = "Hsu MCB best direction"
        '
        'executionPanel
        '
        Me.executionPanel.ColumnCount = 2
        Me.executionPanel.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 152.0!))
        Me.executionPanel.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0!))
        Me.executionPanel.Controls.Add(Me.executionCancel, 0, 0)
        Me.executionPanel.Controls.Add(Me.executionLabel, 1, 0)
        Me.executionPanel.Dock = System.Windows.Forms.DockStyle.Bottom
        Me.executionPanel.Location = New System.Drawing.Point(0, 410)
        Me.executionPanel.Name = "executionPanel"
        Me.executionPanel.Padding = New System.Windows.Forms.Padding(6, 4, 6, 4)
        Me.executionPanel.RowCount = 1
        Me.executionPanel.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0!))
        Me.executionPanel.Size = New System.Drawing.Size(474, 36)
        Me.executionPanel.TabIndex = 100
        Me.executionPanel.Visible = False
        '
        'executionCancel
        '
        Me.executionCancel.AccessibleName = "Cancel execution"
        Me.executionCancel.Dock = System.Windows.Forms.DockStyle.Fill
        Me.executionCancel.Enabled = False
        Me.executionCancel.Location = New System.Drawing.Point(9, 7)
        Me.executionCancel.Name = "executionCancel"
        Me.executionCancel.Size = New System.Drawing.Size(146, 22)
        Me.executionCancel.TabIndex = 0
        Me.executionCancel.Text = "&Cancel execution"
        Me.executionCancel.UseVisualStyleBackColor = True
        '
        'executionLabel
        '
        Me.executionLabel.AccessibleName = "Execution status"
        Me.executionLabel.AutoEllipsis = True
        Me.executionLabel.Dock = System.Windows.Forms.DockStyle.Fill
        Me.executionLabel.Location = New System.Drawing.Point(161, 4)
        Me.executionLabel.Name = "executionLabel"
        Me.executionLabel.Size = New System.Drawing.Size(304, 28)
        Me.executionLabel.TabIndex = 1
        Me.executionLabel.Text = "Ready"
        Me.executionLabel.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        '
        'UibyID
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(8.0!, 16.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(474, 410)
        Me.Controls.Add(Me.executionPanel)
        Me.Controls.Add(Me.progressBarExactCalc)
        Me.Controls.Add(Me.TabControl1)
        Me.Controls.Add(Me.btnHelp)
        Me.Controls.Add(Me.btCompute)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.MinimumSize = New System.Drawing.Size(483, 457)
        Me.Name = "UibyID"
        Me.ShowIcon = False
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.TabControl1.ResumeLayout(False)
        Me.TabPage1.ResumeLayout(False)
        Me.grpOutput.ResumeLayout(False)
        Me.grpOutput.PerformLayout()
        Me.grpInput.ResumeLayout(False)
        Me.grpInput.PerformLayout()
        Me.TabPage_Options.ResumeLayout(False)
        Me.TabPage_Options.PerformLayout()
        Me.TabPage_OptionsKruskalWallis.ResumeLayout(False)
        Me.grpHomogeneity_KruskalWallis.ResumeLayout(False)
        Me.executionPanel.ResumeLayout(False)
        Me.TabPage_OptionsNormality.ResumeLayout(False)
        Me.TabPage_OptionsNormality.PerformLayout()
        Me.grpKolmogorovSmirnov.ResumeLayout(False)
        Me.grpKolmogorovSmirnov.PerformLayout()
        CType(Me.spinBtnAlpha, System.ComponentModel.ISupportInitialize).EndInit()
        Me.grpHomogeneityVariances.ResumeLayout(False)
        Me.grpHomogeneityVariances.PerformLayout()
        Me.grpANOVA1MCP.ResumeLayout(False)
        Me.grpANOVA1MCP.PerformLayout()
        Me.TabPage_OptionsDescriptive.ResumeLayout(False)
        Me.TabPage_OptionsDescriptive.PerformLayout()
        Me.grpDescriptiveStat.ResumeLayout(False)
        Me.grpDescriptiveStat.PerformLayout()
        Me.TabPage_OptionsHistogram.ResumeLayout(False)
        Me.TabPage_OptionsHistogram.PerformLayout()
        Me.grpBinSize.ResumeLayout(False)
        Me.grpBinSize.PerformLayout()
        Me.TabPage_OptionsNormalPlot.ResumeLayout(False)
        Me.TabPage_OptionsNormalPlot.PerformLayout()
        Me.grpReferenceLine.ResumeLayout(False)
        Me.grpReferenceLine.PerformLayout()
        Me.grpNormalScores.ResumeLayout(False)
        Me.grpNormalScores.PerformLayout()
        Me.grpCharts_NormalPlot.ResumeLayout(False)
        Me.grpCharts_NormalPlot.PerformLayout()
        Me.TabPage_OptionsSymmetry.ResumeLayout(False)
        Me.TabPage_OptionsSymmetry.PerformLayout()
        Me.grpSymmetryTest.ResumeLayout(False)
        Me.grpSymmetryTest.PerformLayout()
        Me.TabPage_OptionsOutliers.ResumeLayout(False)
        Me.TabPage_OptionsOutliers.PerformLayout()
        Me.grpOutlierTests.ResumeLayout(False)
        Me.grpOutlierTests.PerformLayout()
        CType(Me.spinBtnAlphaOutliers, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage_OptionsUTT.ResumeLayout(False)
        Me.TabPage_OptionsUTT.PerformLayout()
        Me.grpVarianceModel_UTT.ResumeLayout(False)
        Me.grpVarianceModel_UTT.PerformLayout()
        Me.grpHypothesisType_UTT.ResumeLayout(False)
        Me.grpHypothesisType_UTT.PerformLayout()
        CType(Me.spinBtnAlpha_UTT, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage_OptionsCategoricalHistogram.ResumeLayout(False)
        Me.grpCatHistAppearance.ResumeLayout(False)
        Me.grpCatHistAppearance.PerformLayout()
        CType(Me.nudCatHistSeriesOverlap, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudCatHistGapWidth, System.ComponentModel.ISupportInitialize).EndInit()
        Me.grpCatHistPlotType.ResumeLayout(False)
        Me.grpCatHistPlotType.PerformLayout()
        Me.grpCatHistBinSize.ResumeLayout(False)
        Me.grpCatHistBinSize.PerformLayout()
        Me.TabPage_OptionsViolin.ResumeLayout(False)
        Me.grpScalingDisplay.ResumeLayout(False)
        Me.grpScalingDisplay.PerformLayout()
        Me.grpViolinDensity.ResumeLayout(False)
        Me.grpViolinDensity.PerformLayout()
        CType(Me.nudViolinDensityPoints, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudViolinBandwidthAdjustment, System.ComponentModel.ISupportInitialize).EndInit()
        Me.grpAppearnceViolin.ResumeLayout(False)
        Me.grpAppearnceViolin.PerformLayout()
        CType(Me.nudViolinChartHeight, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudViolinChartWidth, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudViolinFillTransparency, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage_OptionsBoxPlot.ResumeLayout(False)
        Me.TabPage_OptionsBoxPlot.PerformLayout()
        Me.grpBoxDisplay.ResumeLayout(False)
        Me.grpBoxDisplay.PerformLayout()
        Me.grpAppearnceBox.ResumeLayout(False)
        Me.grpAppearnceBox.PerformLayout()
        CType(Me.nudBoxChartHeight, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudBoxChartWidth, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudBoxFillTransparency, System.ComponentModel.ISupportInitialize).EndInit()
        Me.TabPage_CDFplot.ResumeLayout(False)
        Me.grpCDFReference.ResumeLayout(False)
        Me.grpCDFReference.PerformLayout()
        Me.grpCDFPlot.ResumeLayout(False)
        Me.grpCDFPlot.PerformLayout()
        Me.TabPage_CDFplotAppearance.ResumeLayout(False)
        Me.grpCDFAppearance.ResumeLayout(False)
        Me.grpCDFAppearance.PerformLayout()
        CType(Me.nudCDFChartHeight, System.ComponentModel.ISupportInitialize).EndInit()
        CType(Me.nudCDFChartWidth, System.ComponentModel.ISupportInitialize).EndInit()
        Me.ResumeLayout(False)

    End Sub
    Friend WithEvents btCompute As Windows.Forms.Button
    Friend WithEvents btnHelp As Windows.Forms.Button
    Friend WithEvents TabControl1 As Windows.Forms.TabControl
    Friend WithEvents TabPage1 As Windows.Forms.TabPage
    Friend WithEvents grpInput As Windows.Forms.GroupBox
    Friend WithEvents lblRefedit2 As Windows.Forms.Label
    Friend WithEvents lblRefedit1 As Windows.Forms.Label
    Friend WithEvents optByID As Windows.Forms.RadioButton
    Friend WithEvents optByColumn As Windows.Forms.RadioButton
    Friend WithEvents TabPage_Options As Windows.Forms.TabPage
    Friend WithEvents TabPage_OptionsKruskalWallis As Windows.Forms.TabPage
    Friend WithEvents lblKruskalWallisMethod As Windows.Forms.Label
    Friend WithEvents cmbKruskalWallisMethod As Windows.Forms.ComboBox
    Friend WithEvents lblKruskalWallisAdjustment As Windows.Forms.Label
    Friend WithEvents cmbKruskalWallisAdjustment As Windows.Forms.ComboBox
    Friend WithEvents lblKruskalWallisAdjustmentNote As Windows.Forms.Label
    Friend WithEvents lblKruskalWallisAlpha As Windows.Forms.Label
    Friend WithEvents btKruskalWallisReset As Windows.Forms.Button
    Friend WithEvents ckDescriptiveStatistics_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents ckBoxPlot_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents grpHomogeneity_KruskalWallis As Windows.Forms.GroupBox
    Friend WithEvents ckFlignerKilleen_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents ckSquaredRanks_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents ckLevene_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents ckBartlett_KruskalWallis As Windows.Forms.CheckBox
    Friend WithEvents executionPanel As Windows.Forms.TableLayoutPanel
    Friend WithEvents executionCancel As Windows.Forms.Button
    Friend WithEvents executionLabel As Windows.Forms.Label
    Friend WithEvents TabPage_OptionsNormality As Windows.Forms.TabPage
    Friend WithEvents ckDescriptiveStatistics_Normality As Windows.Forms.CheckBox
    Friend WithEvents ckBoxPlot_Normality As Windows.Forms.CheckBox
    Friend WithEvents RefEdit2 As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents RefEdit1 As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents ckBoxPlot As Windows.Forms.CheckBox
    Friend WithEvents ckDescriptiveStatistics As Windows.Forms.CheckBox
    Friend WithEvents ckEstimateOfShift As Windows.Forms.CheckBox
    Friend WithEvents progressBarExactCalc As Windows.Forms.ProgressBar
    Friend WithEvents grpOutput As Windows.Forms.GroupBox
    Friend WithEvents RefEditOutput As Global.BESHStatNG.Excel2007RefEdit
    Friend WithEvents optWorkbook As Windows.Forms.RadioButton
    Friend WithEvents optWorksheet As Windows.Forms.RadioButton
    Friend WithEvents optOutputRange As Windows.Forms.RadioButton
    Friend WithEvents ckWelch As Windows.Forms.CheckBox
    Friend WithEvents grpANOVA1MCP As Windows.Forms.GroupBox
    Friend WithEvents ckGamesHowell As Windows.Forms.CheckBox
    Friend WithEvents ckBonferroni As Windows.Forms.CheckBox
    Friend WithEvents ckLSD As Windows.Forms.CheckBox
    Friend WithEvents ckTukey As Windows.Forms.CheckBox
    Friend WithEvents grpHomogeneityVariances As Windows.Forms.GroupBox
    Friend WithEvents ckCochranC As Windows.Forms.CheckBox
    Friend WithEvents grpKolmogorovSmirnov As Windows.Forms.GroupBox
    Friend WithEvents ckKolmogorovSmirnov As Windows.Forms.CheckBox
    Friend WithEvents cmbKsNullMode As Windows.Forms.ComboBox
    Friend WithEvents txtKsMean As Windows.Forms.TextBox
    Friend WithEvents txtKsStandardDeviation As Windows.Forms.TextBox
    Friend WithEvents cmbKsReplicates As Windows.Forms.ComboBox
    Friend WithEvents lblKsMean As Windows.Forms.Label
    Friend WithEvents lblKsStandardDeviation As Windows.Forms.Label
    Friend WithEvents lblKsReplicates As Windows.Forms.Label
    Friend WithEvents lblKsAlpha As Windows.Forms.Label

    Friend WithEvents ckLevene As Windows.Forms.CheckBox
    Friend WithEvents ckBartlett As Windows.Forms.CheckBox
    Friend WithEvents ckSquaredRanks As Windows.Forms.CheckBox
    Friend WithEvents ckFlignerKilleen As Windows.Forms.CheckBox
    Friend WithEvents TabPage_OptionsDescriptive As Windows.Forms.TabPage
    Friend WithEvents grpDescriptiveStat As Windows.Forms.GroupBox
    Friend WithEvents ckShapiroWilk As Windows.Forms.CheckBox
    Friend WithEvents ckVariance As Windows.Forms.CheckBox
    Friend WithEvents ckCV As Windows.Forms.CheckBox
    Friend WithEvents ckMedian As Windows.Forms.CheckBox
    Friend WithEvents ckMean As Windows.Forms.CheckBox
    Friend WithEvents ckN As Windows.Forms.CheckBox
    Friend WithEvents ckBoxPlot_Descriptive As Windows.Forms.CheckBox
    Friend WithEvents ckRange As Windows.Forms.CheckBox
    Friend WithEvents ckMax As Windows.Forms.CheckBox
    Friend WithEvents ckMin As Windows.Forms.CheckBox
    Friend WithEvents ckIQR As Windows.Forms.CheckBox
    Friend WithEvents ckQ3 As Windows.Forms.CheckBox
    Friend WithEvents ckQ1 As Windows.Forms.CheckBox
    Friend WithEvents ckKurtosis As Windows.Forms.CheckBox
    Friend WithEvents ckSkewness As Windows.Forms.CheckBox
    Friend WithEvents ckSEM As Windows.Forms.CheckBox
    Friend WithEvents ckSD As Windows.Forms.CheckBox
    Friend WithEvents TabPage_OptionsHistogram As Windows.Forms.TabPage
    Friend WithEvents grpBinSize As Windows.Forms.GroupBox
    Friend WithEvents optScott As Windows.Forms.RadioButton
    Friend WithEvents optFreedmanDiaconis As Windows.Forms.RadioButton
    Friend WithEvents optDoane As Windows.Forms.RadioButton
    Friend WithEvents optSturges As Windows.Forms.RadioButton
    Friend WithEvents ckDescriptive_Histogram As Windows.Forms.CheckBox
    Friend WithEvents ckOverlay As Windows.Forms.CheckBox
    Friend WithEvents TabPage_OptionsNormalPlot As Windows.Forms.TabPage
    Friend WithEvents grpReferenceLine As Windows.Forms.GroupBox
    Friend WithEvents optR As Windows.Forms.RadioButton
    Friend WithEvents optOLS As Windows.Forms.RadioButton
    Friend WithEvents optSPSS As Windows.Forms.RadioButton
    Friend WithEvents grpNormalScores As Windows.Forms.GroupBox
    Friend WithEvents optVanDerWaerden As Windows.Forms.RadioButton
    Friend WithEvents optRankit As Windows.Forms.RadioButton
    Friend WithEvents optBlom As Windows.Forms.RadioButton
    Friend WithEvents TabPage_OptionsSymmetry As Windows.Forms.TabPage
    Friend WithEvents ckSymmetryPlot As Windows.Forms.CheckBox
    Friend WithEvents ckDescriptive_Symmetry As Windows.Forms.CheckBox
    Friend WithEvents grpSymmetryTest As Windows.Forms.GroupBox
    Friend WithEvents optCM As Windows.Forms.RadioButton
    Friend WithEvents optMGG As Windows.Forms.RadioButton
    Friend WithEvents TabPage_OptionsOutliers As Windows.Forms.TabPage
    Friend WithEvents ckDescriptive_Outliers As Windows.Forms.CheckBox
    Friend WithEvents grpOutlierTests As Windows.Forms.GroupBox
    Friend WithEvents optGrubbs As Windows.Forms.RadioButton
    Friend WithEvents optRosner As Windows.Forms.RadioButton
    Friend WithEvents lblAlphaOutliers As Windows.Forms.Label
    Friend WithEvents spinBtnAlphaOutliers As Windows.Forms.NumericUpDown
    Friend WithEvents ckBoxPlot_Outliers As Windows.Forms.CheckBox
    Friend WithEvents ckDescriptive_NormalPlot As Windows.Forms.CheckBox
    Friend WithEvents grpCharts_NormalPlot As Windows.Forms.GroupBox
    Friend WithEvents ckNormalPlot As Windows.Forms.CheckBox
    Friend WithEvents ckDetrendedNormalPlot As Windows.Forms.CheckBox
    Friend WithEvents lblAlpha As Windows.Forms.Label
    Friend WithEvents spinBtnAlpha As Windows.Forms.NumericUpDown
    Friend WithEvents TabPage_OptionsUTT As Windows.Forms.TabPage
    Friend WithEvents grpHypothesisType_UTT As Windows.Forms.GroupBox
    Friend WithEvents optHypothesisEquivalence_UTT As Windows.Forms.RadioButton
    Friend WithEvents optHypothesisNonInferiority_UTT As Windows.Forms.RadioButton
    Friend WithEvents optHypothesisSuperiority_UTT As Windows.Forms.RadioButton
    Friend WithEvents lblAlpha_UTT As Windows.Forms.Label
    Friend WithEvents spinBtnAlpha_UTT As Windows.Forms.NumericUpDown
    Friend WithEvents ckBoxPlot_UTT As Windows.Forms.CheckBox
    Friend WithEvents ckDescriptiveStatistics_UTT As Windows.Forms.CheckBox
    Friend WithEvents tbMargin_UTT As Windows.Forms.TextBox
    Friend WithEvents lblMargin_UTT As Windows.Forms.Label
    Friend WithEvents grpVarianceModel_UTT As Windows.Forms.GroupBox
    Friend WithEvents optVarianceEqual_UTT As Windows.Forms.RadioButton
    Friend WithEvents optVarianceWelch_UTT As Windows.Forms.RadioButton
    Friend WithEvents lblMarginHint_UTT As Windows.Forms.Label
    Friend WithEvents TabPage_OptionsCategoricalHistogram As Windows.Forms.TabPage
    Friend WithEvents grpCatHistBinSize As Windows.Forms.GroupBox
    Friend WithEvents optCatHistScott As Windows.Forms.RadioButton
    Friend WithEvents optCatHistFreedmanDiaconis As Windows.Forms.RadioButton
    Friend WithEvents optCatHistDoan As Windows.Forms.RadioButton
    Friend WithEvents optCatHistSturges As Windows.Forms.RadioButton
    Friend WithEvents grpCatHistAppearance As Windows.Forms.GroupBox
    Friend WithEvents grpCatHistPlotType As Windows.Forms.GroupBox
    Friend WithEvents optCatHistDifferentSampleSizes As Windows.Forms.RadioButton
    Friend WithEvents optCatHistStackedBar As Windows.Forms.RadioButton
    Friend WithEvents optCatHistBarsWithLegend As Windows.Forms.RadioButton
    Friend WithEvents lblCatHistGapWidth As Windows.Forms.Label
    Friend WithEvents nudCatHistGapWidth As Windows.Forms.NumericUpDown
    Friend WithEvents nudCatHistSeriesOverlap As Windows.Forms.NumericUpDown
    Friend WithEvents lblCatHistSeriesOverlap As Windows.Forms.Label
    Friend WithEvents cmbCatHistPalette As Windows.Forms.ComboBox
    Friend WithEvents lblCatHistPalette As Windows.Forms.Label
    Friend WithEvents TabPage_OptionsViolin As Windows.Forms.TabPage
    Friend WithEvents grpAppearnceViolin As Windows.Forms.GroupBox
    Friend WithEvents cmbViolinPalette As Windows.Forms.ComboBox
    Friend WithEvents lblViolinPalette As Windows.Forms.Label
    Friend WithEvents nudViolinFillTransparency As Windows.Forms.NumericUpDown
    Friend WithEvents lblViolinFillTransparency As Windows.Forms.Label
    Friend WithEvents cbViolinHorizontalGridlines As Windows.Forms.CheckBox
    Friend WithEvents cbViolinOutline As Windows.Forms.CheckBox
    Friend WithEvents grpViolinDensity As Windows.Forms.GroupBox
    Friend WithEvents nudViolinBandwidthAdjustment As Windows.Forms.NumericUpDown
    Friend WithEvents lblViolinBandwidthAdjustment As Windows.Forms.Label
    Friend WithEvents cmbViolinBandwidth As Windows.Forms.ComboBox
    Friend WithEvents lblViolinBandwidth As Windows.Forms.Label
    Friend WithEvents nudViolinDensityPoints As Windows.Forms.NumericUpDown
    Friend WithEvents lblViolinDensityPoints As Windows.Forms.Label
    Friend WithEvents grpScalingDisplay As Windows.Forms.GroupBox
    Friend WithEvents cmdViolinMedian As Windows.Forms.CheckBox
    Friend WithEvents cbViolinInnerBoxPlot As Windows.Forms.CheckBox
    Friend WithEvents cmdViolinScaling As Windows.Forms.ComboBox
    Friend WithEvents lblViolinScaling As Windows.Forms.Label
    Friend WithEvents cbViolinConnectMeans As Windows.Forms.CheckBox
    Friend WithEvents cbViolinConnectMinima As Windows.Forms.CheckBox
    Friend WithEvents cbViolinConnectMaxima As Windows.Forms.CheckBox
    Friend WithEvents cmdViolinMean As Windows.Forms.CheckBox
    Friend WithEvents cmdViolinTrimDensity As Windows.Forms.CheckBox
    Friend WithEvents cmdViolinIndividualObs As Windows.Forms.CheckBox
    Friend WithEvents nudViolinChartHeight As Windows.Forms.NumericUpDown
    Friend WithEvents lblViolinChartHeight As Windows.Forms.Label
    Friend WithEvents nudViolinChartWidth As Windows.Forms.NumericUpDown
    Friend WithEvents lblViolinChartWidth As Windows.Forms.Label
    Friend WithEvents ckHistogramPrettyBreaks As Windows.Forms.CheckBox
    Friend WithEvents ckCategoricalHistogramPrettyBreaks As Windows.Forms.CheckBox
    Friend WithEvents ckBoxPlot_Histogram As Windows.Forms.CheckBox
    Friend WithEvents optCatHistComparativeHorizontal As Windows.Forms.RadioButton
    Friend WithEvents optCatHistComparativeVertical As Windows.Forms.RadioButton
    Friend WithEvents TabPage_OptionsBoxPlot As Windows.Forms.TabPage
    Friend WithEvents ckDescriptiveStatistics_Box As Windows.Forms.CheckBox
    Friend WithEvents grpAppearnceBox As Windows.Forms.GroupBox
    Friend WithEvents nudBoxChartHeight As Windows.Forms.NumericUpDown
    Friend WithEvents lblBoxChartHeight As Windows.Forms.Label
    Friend WithEvents nudBoxChartWidth As Windows.Forms.NumericUpDown
    Friend WithEvents lblBoxChartWidth As Windows.Forms.Label
    Friend WithEvents cbBoxHorizontalGridlines As Windows.Forms.CheckBox
    Friend WithEvents cbBoxOutline As Windows.Forms.CheckBox
    Friend WithEvents cmbBoxPalette As Windows.Forms.ComboBox
    Friend WithEvents lblBoxPalette As Windows.Forms.Label
    Friend WithEvents nudBoxFillTransparency As Windows.Forms.NumericUpDown
    Friend WithEvents lblBoxFillTransparency As Windows.Forms.Label
    Friend WithEvents grpBoxDisplay As Windows.Forms.GroupBox
    Friend WithEvents ckBoxConnectMeans As Windows.Forms.CheckBox
    Friend WithEvents cmdBoxIndividualObs As Windows.Forms.CheckBox
    Friend WithEvents cmdBoxMean As Windows.Forms.CheckBox
    Friend WithEvents TabPage_CDFplot As Windows.Forms.TabPage
    Friend WithEvents grpCDFPlot As Windows.Forms.GroupBox
    Friend WithEvents cmbCDFDistribution As Windows.Forms.ComboBox
    Friend WithEvents lblCDFDistribution As Windows.Forms.Label
    Friend WithEvents cmbCDFPlotType As Windows.Forms.ComboBox
    Friend WithEvents lblCDFPlotType As Windows.Forms.Label
    Friend WithEvents cmbCDFYScale As Windows.Forms.ComboBox
    Friend WithEvents lblCDFYScale As Windows.Forms.Label
    Friend WithEvents cmbCDFEmpiricalMethod As Windows.Forms.ComboBox
    Friend WithEvents lblCDFEmpiricalMethod As Windows.Forms.Label
    Friend WithEvents grpCDFReference As Windows.Forms.GroupBox
    Friend WithEvents lblCDFPercentiles As Windows.Forms.Label
    Friend WithEvents ckCDFPercentileLines As Windows.Forms.CheckBox
    Friend WithEvents ckCDFExtendEmpirical As Windows.Forms.CheckBox
    Friend WithEvents ckCDFPercentileLabels As Windows.Forms.CheckBox
    Friend WithEvents txtCDFPercentiles As Windows.Forms.TextBox
    Friend WithEvents TabPage_CDFplotAppearance As Windows.Forms.TabPage
    Friend WithEvents grpCDFAppearance As Windows.Forms.GroupBox
    Friend WithEvents optCDFSeparate As Windows.Forms.RadioButton
    Friend WithEvents optCDFOverlay As Windows.Forms.RadioButton
    Friend WithEvents nudCDFChartHeight As Windows.Forms.NumericUpDown
    Friend WithEvents lblCDFChartHeight As Windows.Forms.Label
    Friend WithEvents nudCDFChartWidth As Windows.Forms.NumericUpDown
    Friend WithEvents lblCDFChartWidth As Windows.Forms.Label
    Friend WithEvents ckCDFHorizontalGridlines As Windows.Forms.CheckBox
    Friend WithEvents ckCDFVerticalGridlines As Windows.Forms.CheckBox
    Friend WithEvents cmbCDFPalette As Windows.Forms.ComboBox
    Friend WithEvents lblCDFPalette As Windows.Forms.Label
    Friend WithEvents ckCDFShowLegend As Windows.Forms.CheckBox
    Friend WithEvents cmbCDFLegendMode As Windows.Forms.ComboBox
    Friend WithEvents lblCDFLegendMode As Windows.Forms.Label
    Friend WithEvents ckDunnett As Windows.Forms.CheckBox
    Friend WithEvents cmbDunnettControl As Windows.Forms.ComboBox
    Friend WithEvents btDunnettChoices As Windows.Forms.Button
    Friend WithEvents ckHsuMcb As Windows.Forms.CheckBox
    Friend WithEvents cmbHsuMcbBest As Windows.Forms.ComboBox
End Class
