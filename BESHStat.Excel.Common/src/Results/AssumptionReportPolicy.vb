Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports BESHStatNG.Core.DataManagement
Imports BESHStatNG.Core.assumptions

Imports System
Imports System.Collections.Generic
Imports System.Collections.ObjectModel
Imports System.Linq
Imports System.Threading


    Public Enum AssumptionReportKind
        Normality
        Outliers
        Homogeneity
        Descriptive
        Symmetry
    End Enum

    Public Enum AssumptionOutlierMethod
        None
        Grubbs
        Rosner
    End Enum

    Public Enum AssumptionSymmetryMethod
        MiaoGelGastwirth
        CabilioMasaro
    End Enum

    <Flags>
    Public Enum HomogeneityMethods
        None = 0
        FlignerKilleen = 1
        LeveneMedian = 2
        SquaredRanks = 4
        Bartlett = 8
        All = 15
    End Enum

    Public Enum AssumptionOutputStage
        PrimaryTable
        DescriptiveTable
        WindowsBoxSummaryAndChart
    End Enum

    Friend NotInheritable Class NormalityReportMethod
        Friend Sub New(key As String, block As Integer, minimum As Integer, maximum As Integer,
                       heading As String, statisticLabel As String, probabilityLabel As String, approximate As Boolean)
            Me.Key = key
            Me.FirstBodyIndex = 3 * block
            Me.Minimum = minimum
            Me.Maximum = maximum
            Me.Heading = heading
            Me.StatisticLabel = statisticLabel
            Me.ProbabilityLabel = probabilityLabel
            Me.Approximate = approximate
        End Sub

        Friend ReadOnly Property Key As String
        Friend ReadOnly Property FirstBodyIndex As Integer
        Friend ReadOnly Property Minimum As Integer
        Friend ReadOnly Property Maximum As Integer
        Friend ReadOnly Property Heading As String
        Friend ReadOnly Property StatisticLabel As String
        Friend ReadOnly Property ProbabilityLabel As String
        Friend ReadOnly Property Approximate As Boolean

        Friend ReadOnly Property ProbabilityBodyRow As Integer
            Get
                Return FirstBodyIndex + 3
            End Get
        End Property

        Friend Function IsEligible(observationCount As Integer) As Boolean
            Return observationCount >= Minimum AndAlso observationCount <= Maximum
        End Function
    End Class

    ''' <summary>Size eligibility and ordered worksheet layout for the Normality command.</summary>
    Public NotInheritable Class NormalityReportEligibility
        Friend Shared ReadOnly ShapiroMethod As New NormalityReportMethod("shapiro", 0, 4, 4999,
            "Shapiro-Wilk test", "Test statistics", "Two-sided P-value", False)
        Friend Shared ReadOnly DAgostinoMethod As New NormalityReportMethod("dagostino", 1, 9, Integer.MaxValue,
            "D'Agostino-Pearson K2 test", "Test statistics", "Two-sided P-value", True)
        Friend Shared ReadOnly AndersonMethod As New NormalityReportMethod("anderson", 2, 8, 8192,
            "Anderson Darling test", "Adjusted AD statistic", "Approximate upper-tail p-value", True)
        Friend Shared ReadOnly ShapiroFranciaMethod As New NormalityReportMethod("shapiro-francia", 3,
            FittedNormalTests.ShapiroFranciaMinimum, FittedNormalTests.ShapiroFranciaMaximum,
            "Shapiro–Francia test", "W′ statistic", "Approximate lower-tail p-value", True)
        Friend Shared ReadOnly CramerVonMisesMethod As New NormalityReportMethod("cramer-von-mises", 4,
            FittedNormalTests.CramerVonMisesMinimum, Integer.MaxValue,
            "Cramér–von Mises test", "W² statistic", "Approximate upper-tail p-value", True)
        Friend Shared ReadOnly Methods As IReadOnlyList(Of NormalityReportMethod) = Array.AsReadOnly({
            ShapiroMethod, DAgostinoMethod, AndersonMethod, ShapiroFranciaMethod, CramerVonMisesMethod})

        Public Sub New(observationCount As Integer)
            Shapiro = ShapiroMethod.IsEligible(observationCount)
            DAgostino = DAgostinoMethod.IsEligible(observationCount)
            AndersonDarling = AndersonMethod.IsEligible(observationCount)
            ShapiroFrancia = ShapiroFranciaMethod.IsEligible(observationCount)
            CramerVonMises = CramerVonMisesMethod.IsEligible(observationCount)
        End Sub

        Public ReadOnly Property Shapiro As Boolean
        Public ReadOnly Property DAgostino As Boolean
        Public ReadOnly Property AndersonDarling As Boolean
        Public ReadOnly Property ShapiroFrancia As Boolean
        Public ReadOnly Property CramerVonMises As Boolean
    End Class

    ''' <summary>Original, immutable observations. Sources refer only to these observations,
    ''' never to the reordered Core scratch buffers used by legacy graphics.</summary>
    Public NotInheritable Class AssumptionReportInput
        Private ReadOnly _groups As Double()()
        Private ReadOnly _names As String()
        Private ReadOnly _sources As IReadOnlyList(Of UnivariateObservationSource)
        Public Sub New(groups As Double()(), names As String(), Optional sources As IEnumerable(Of UnivariateObservationSource) = Nothing)
            Me.New(groups, names, sources, Nothing)
        End Sub

        Friend Sub New(groups As Double()(), names As String(), sources As IEnumerable(Of UnivariateObservationSource),
                       groupKeys As IEnumerable(Of String))
            _groups = CopyGroups(groups)
            _names = If(names Is Nothing, Nothing, DirectCast(names.Clone(), String()))
            _sources = New ReadOnlyCollection(Of UnivariateObservationSource)(If(sources, Array.Empty(Of UnivariateObservationSource)()).ToList())
            Me.GroupKeys = Array.AsReadOnly(If(groupKeys, Array.Empty(Of String)()).ToArray())
        End Sub
        Friend ReadOnly Property GroupKeys As IReadOnlyList(Of String)
        Public ReadOnly Property Groups As Double()()
            Get
                Return CopyGroups(_groups)
            End Get
        End Property
        Public ReadOnly Property Names As String()
            Get
                Return If(_names Is Nothing, Nothing, DirectCast(_names.Clone(), String()))
            End Get
        End Property
        Public ReadOnly Property Sources As IReadOnlyList(Of UnivariateObservationSource)
            Get
                Return _sources
            End Get
        End Property
        Friend Shared Function CopyGroups(groups As Double()()) As Double()()
            If groups Is Nothing Then Return Nothing
            Return groups.Select(Function(g) If(g Is Nothing, Nothing, DirectCast(g.Clone(), Double()))).ToArray()
        End Function
    End Class

    ''' <summary>View-independent option snapshot. Decimal alpha preserves the existing
    ''' outlier table cell type; no localized number parsing occurs here.</summary>
    Public NotInheritable Class AssumptionReportOptions
        Private ReadOnly _statistics As String()
        Public Sub New(kind As AssumptionReportKind,
                       Optional outlierMethod As AssumptionOutlierMethod = AssumptionOutlierMethod.None,
                       Optional alpha As Decimal = 0.05D,
                       Optional homogeneity As HomogeneityMethods = HomogeneityMethods.None,
                       Optional symmetry As AssumptionSymmetryMethod = AssumptionSymmetryMethod.MiaoGelGastwirth,
                       Optional descriptive As Boolean = False, Optional boxSummary As Boolean = False,
                       Optional statistics As IEnumerable(Of String) = Nothing)
            Me.Kind = kind
            Me.OutlierMethod = outlierMethod
            Me.Alpha = alpha
            Me.Homogeneity = homogeneity
            Me.Symmetry = symmetry
            Me.IncludeDescriptive = descriptive
            Me.IncludeBoxSummary = boxSummary
            _statistics = If(statistics Is Nothing, Nothing, statistics.ToArray())
        End Sub
        'Additive explicit option; preserve the old eight-argument constructor ABI.
        Public Sub New(kind As AssumptionReportKind, cochranC As CochranCOptions,
                       Optional outlierMethod As AssumptionOutlierMethod = AssumptionOutlierMethod.None,
                       Optional alpha As Decimal = 0.05D, Optional homogeneity As HomogeneityMethods = HomogeneityMethods.None,
                       Optional symmetry As AssumptionSymmetryMethod = AssumptionSymmetryMethod.MiaoGelGastwirth,
                       Optional descriptive As Boolean = False, Optional boxSummary As Boolean = False,
                       Optional statistics As IEnumerable(Of String) = Nothing)
            Me.New(kind,outlierMethod,alpha,homogeneity,symmetry,descriptive,boxSummary,statistics)
            Me.CochranC=cochranC
        End Sub
        'Additive explicit KS constructor; preserve both existing constructor signatures.
        Public Sub New(kind As AssumptionReportKind,ks As KolmogorovSmirnovNormalityOptions,descriptive As Boolean,boxSummary As Boolean,alpha As Double)
            Me.New(kind,descriptive:=descriptive,boxSummary:=boxSummary)
            'Keep legacy Decimal alpha ABI; the independent KS level retains full Double range.
            If alpha>=1.0E-28 AndAlso alpha<1 Then Me.Alpha=CDec(alpha)
            Me.KolmogorovSmirnov=ks
            Me.KolmogorovSmirnovAlpha=alpha
        End Sub
        Public ReadOnly Property KolmogorovSmirnov As KolmogorovSmirnovNormalityOptions
        Public ReadOnly Property KolmogorovSmirnovAlpha As Double?
        Public ReadOnly Property CochranC As CochranCOptions
        Public ReadOnly Property Kind As AssumptionReportKind
        Public ReadOnly Property OutlierMethod As AssumptionOutlierMethod
        Public ReadOnly Property Alpha As Decimal
        Public ReadOnly Property Homogeneity As HomogeneityMethods
        Public ReadOnly Property Symmetry As AssumptionSymmetryMethod
        Public ReadOnly Property IncludeDescriptive As Boolean
        Public ReadOnly Property IncludeBoxSummary As Boolean
        Public ReadOnly Property Statistics As IReadOnlyList(Of String)
            Get
                Return If(_statistics Is Nothing, Nothing, Array.AsReadOnly(DirectCast(_statistics.Clone(), String())))
            End Get
        End Property
    End Class

    ''' <summary>Immutable report components and writer hints. Produces a fresh legacy table
    ''' or existing portable output artifact; neither contains native host references.</summary>
    Public NotInheritable Class AssumptionTableSpecification
        Private ReadOnly _body As Object(,)
        Private ReadOnly _headers As String()()
        Private ReadOnly _left As String()
        Private ReadOnly _title As String
        Private ReadOnly _pvalues As ResultTableCellAddress()
        Private ReadOnly _adjust As Boolean
        Private ReadOnly _footnotes As String()
        Friend Sub New(body As Object(,), headers As String()(), Optional left As String() = Nothing,
                       Optional title As String = Nothing, Optional pvalues As IEnumerable(Of ResultTableCellAddress) = Nothing,
                       Optional adjust As Boolean = False, Optional footnotes As String() = Nothing)
            _body = If(body Is Nothing, Nothing, DirectCast(body.Clone(), Object(,)))
            _headers = headers.Select(Function(h) DirectCast(h.Clone(), String())).ToArray()
            _left = If(left Is Nothing, Nothing, DirectCast(left.Clone(), String()))
            _title = title
            _pvalues = If(pvalues, Array.Empty(Of ResultTableCellAddress)()).ToArray()
            _adjust = adjust
            _footnotes = If(footnotes,Array.Empty(Of String)()).ToArray()
        End Sub
        Public Function ToLegacyTable() As ResultTable
            Dim table As New ResultTable
            table.SetBody(If(_body Is Nothing, Nothing, DirectCast(_body.Clone(), Object(,))))
            For Each header In _headers
                table.AddHeaderTopRow(DirectCast(header.Clone(), String()))
            Next
            If _left IsNot Nothing Then table.AddHeaderLeftRow(DirectCast(_left.Clone(), String()))
            If _title IsNot Nothing Then table.AddTitle(_title)
            For Each cell In _pvalues
                table.AddPvalueCellToFormat(cell.BodyRow, cell.BodyColumn)
            Next
            For Each note In _footnotes : table.AddFootnote(note) : Next
            table.bLeftHeaderAdjustUp = _adjust
            Return table
        End Function
        Public Function ToArtifact(index As Integer) As AnalysisTableArtifact
            Return New AnalysisTableArtifact(index, ToLegacyTable().ToOutputModel())
        End Function
    End Class

    Public NotInheritable Class AssumptionReportResult
        Private ReadOnly _working As Double()()
        Private ReadOnly _failure As Exception
        Friend Sub New(tables As IEnumerable(Of AssumptionTableSpecification), issues As IEnumerable(Of SpreadsheetValidationIssue),
                       stages As IEnumerable(Of AssumptionOutputStage), working As Double()(), failure As Exception, Optional cochranC As CochranCPrepared=Nothing)
            Me.New(tables,issues,stages,working,failure,cochranC,Nothing)
        End Sub
        Friend Sub New(tables As IEnumerable(Of AssumptionTableSpecification),issues As IEnumerable(Of SpreadsheetValidationIssue),stages As IEnumerable(Of AssumptionOutputStage),working As Double()(),failure As Exception,cochranC As CochranCPrepared,ks As IReadOnlyList(Of KolmogorovSmirnovGroupResult))
            Me.New(tables,issues,stages,working,failure,cochranC,ks,Nothing)
        End Sub
        Friend Sub New(tables As IEnumerable(Of AssumptionTableSpecification),issues As IEnumerable(Of SpreadsheetValidationIssue),stages As IEnumerable(Of AssumptionOutputStage),working As Double()(),failure As Exception,cochranC As CochranCPrepared,ks As IReadOnlyList(Of KolmogorovSmirnovGroupResult),grubbs As IReadOnlyList(Of GrubbsGroupResult))
            Me.New(tables, issues, stages, working, failure, cochranC, ks, grubbs, Nothing)
        End Sub
        Friend Sub New(tables As IEnumerable(Of AssumptionTableSpecification),issues As IEnumerable(Of SpreadsheetValidationIssue),stages As IEnumerable(Of AssumptionOutputStage),working As Double()(),failure As Exception,cochranC As CochranCPrepared,ks As IReadOnlyList(Of KolmogorovSmirnovGroupResult),grubbs As IReadOnlyList(Of GrubbsGroupResult),box As BoxPlotSeriesData)
            Me.New(tables, issues, stages, working, failure, cochranC, ks, grubbs, box, Nothing)
        End Sub
        Friend Sub New(tables As IEnumerable(Of AssumptionTableSpecification), issues As IEnumerable(Of SpreadsheetValidationIssue),
                       stages As IEnumerable(Of AssumptionOutputStage), working As Double()(), failure As Exception,
                       cochranC As CochranCPrepared, ks As IReadOnlyList(Of KolmogorovSmirnovGroupResult),
                       grubbs As IReadOnlyList(Of GrubbsGroupResult), box As BoxPlotSeriesData, rosner As IReadOnlyList(Of RosnerGroupResult))
            Me.BoxPlot = box
            Me.RosnerResults = If(rosner, Array.Empty(Of RosnerGroupResult)())
            Me.GrubbsResults=If(grubbs,Array.Empty(Of GrubbsGroupResult)())
            Me.KolmogorovSmirnov=If(ks,Array.Empty(Of KolmogorovSmirnovGroupResult)())
            Me.Tables = tables.ToList().AsReadOnly()
            Me.Validation = New SpreadsheetValidationReport(issues)
            Me.Stages = stages.ToList().AsReadOnly()
            _working = AssumptionReportInput.CopyGroups(working)
            _failure = failure
            Me.CochranC=cochranC
        End Sub
        Public ReadOnly Property GrubbsResults As IReadOnlyList(Of GrubbsGroupResult)
        Public ReadOnly Property RosnerResults As IReadOnlyList(Of RosnerGroupResult)
        Public ReadOnly Property BoxPlot As BoxPlotSeriesData
        Public ReadOnly Property KolmogorovSmirnov As IReadOnlyList(Of KolmogorovSmirnovGroupResult)
        Public ReadOnly Property CochranC As CochranCPrepared
        Public ReadOnly Property Tables As IReadOnlyList(Of AssumptionTableSpecification)
        Public ReadOnly Property Validation As SpreadsheetValidationReport
        Public ReadOnly Property Stages As IReadOnlyList(Of AssumptionOutputStage)
        Public ReadOnly Property Success As Boolean
            Get
                Return Not Validation.HasErrors
            End Get
        End Property
        Public ReadOnly Property BlankRowsBetweenTables As Integer = 1
        ''' <summary>Legacy-only computational scratch. NO physical-row identity is asserted.
        ''' Kept separate from original input/provenance because Core sorts in place.</summary>
        Public ReadOnly Property LegacyWorkingGroups As Double()()
            Get
                Return AssumptionReportInput.CopyGroups(_working)
            End Get
        End Property
        ''' <summary>Compatibility facade for the existing host's outer exception handler.
        ''' Portable consumers inspect Validation and never need this facade.</summary>
        Public Sub ThrowIfFailed()
            If Success Then Return
            If _failure IsNot Nothing Then Throw _failure
            Throw New SpreadsheetInputValidationException(Validation)
        End Sub
    End Class

    Public NotInheritable Class AssumptionReportPolicy
        Private Sub New()
        End Sub

        Public Shared Function Build(input As AssumptionReportInput, options As AssumptionReportOptions,
                                     Optional cancellation As CancellationToken = Nothing) As AssumptionReportResult
            Return BuildWithCochranPlot(input,options,cancellation,AddressOf CochranCPrepared.Prepare)
        End Function
        Friend Shared Function BuildWithCochranPlot(input As AssumptionReportInput,options As AssumptionReportOptions,cancellation As CancellationToken,prepareCochran As Func(Of AssumptionReportInput,CochranCOptions,Double,CancellationToken,CochranCPrepared)) As AssumptionReportResult
            Return BuildWithPreparedBox(input, options, cancellation, prepareCochran, input)
        End Function
        Friend Shared Function BuildWithPreparedBox(input As AssumptionReportInput,options As AssumptionReportOptions,cancellation As CancellationToken,prepareCochran As Func(Of AssumptionReportInput,CochranCOptions,Double,CancellationToken,CochranCPrepared),originalBoxInput As AssumptionReportInput) As AssumptionReportResult
            Return BuildWithPreparedBox(input, options, cancellation, prepareCochran, originalBoxInput, Nothing)
        End Function
        Friend Shared Function BuildPortableOutliers(input As AssumptionReportInput, options As AssumptionReportOptions,
                                                      cancellation As CancellationToken, effectiveAlpha As Double) As AssumptionReportResult
            If Not (effectiveAlpha > 0.0R AndAlso effectiveAlpha < 1.0R) Then Throw New ArgumentOutOfRangeException(NameOf(effectiveAlpha))
            Return BuildWithPreparedBox(input, options, cancellation, AddressOf CochranCPrepared.Prepare, input, effectiveAlpha)
        End Function
        Friend Shared Function BuildPortableVarianceOrSymmetry(input As AssumptionReportInput, options As AssumptionReportOptions,
                                                                cancellation As CancellationToken) As AssumptionReportResult
            Return BuildWithPreparedBox(input, options, cancellation, AddressOf CochranCPrepared.Prepare, input, Nothing, True)
        End Function
        Private Shared Function BuildWithPreparedBox(input As AssumptionReportInput, options As AssumptionReportOptions,
                                                      cancellation As CancellationToken,
                                                      prepareCochran As Func(Of AssumptionReportInput, CochranCOptions, Double, CancellationToken, CochranCPrepared),
                                                      originalBoxInput As AssumptionReportInput, portableOutlierAlpha As Double?,
                                                      Optional portableInference As Boolean = False) As AssumptionReportResult
            Dim tables As New List(Of AssumptionTableSpecification)
            Dim issues As New List(Of SpreadsheetValidationIssue)
            Dim stages As New List(Of AssumptionOutputStage)
            Dim groups = If(input Is Nothing, Nothing, input.Groups)
            Dim names = If(input Is Nothing, Nothing, input.Names)
            Dim failure As Exception = Nothing
            Dim cochranC As CochranCPrepared=Nothing
            Dim ks As IReadOnlyList(Of KolmogorovSmirnovGroupResult)=Array.Empty(Of KolmogorovSmirnovGroupResult)()
            Dim grubbs As New List(Of GrubbsGroupResult)
            Dim rosner As New List(Of RosnerGroupResult)
            Dim box As BoxPlotSeriesData = Nothing
            Validate(input, options, groups, names, issues)
            If issues.Any(Function(i) i.Severity = SpreadsheetValidationSeverity.Error) Then Return New AssumptionReportResult(tables, issues, stages, groups, Nothing)
            Try
                cancellation.ThrowIfCancellationRequested()
                If options.CochranC IsNot Nothing Then
                    If options.Kind<>AssumptionReportKind.Homogeneity Then Throw New ArgumentException("Cochran C is only available for independent homogeneity reports.")
                    cochranC=prepareCochran(input,options.CochranC,CDbl(options.Alpha),cancellation)
                End If
                If options.KolmogorovSmirnov IsNot Nothing Then
                    If options.Kind<>AssumptionReportKind.Normality Then Throw New ArgumentException("KS selection is available only in Normality reports.")
                    'The original admitted snapshot precedes every legacy in-place sort.
                    ks=KolmogorovSmirnovNormalityPreparation.Prepare(input,options.KolmogorovSmirnov,If(options.KolmogorovSmirnovAlpha,CDbl(options.Alpha)),cancellation)
                End If
                Select Case options.Kind
                    Case AssumptionReportKind.Normality
                        If options.KolmogorovSmirnov Is Nothing Then
                            tables.Add(Normality(groups,names,issues,cancellation))
                        Else
                            tables.Add(NormalityKsSelected(groups,names,issues,cancellation))
                            tables.AddRange(ks.Select(Function(g) g.Table))
                        End If
                    Case AssumptionReportKind.Outliers
                        tables.Add(Outliers(groups, names, options, issues, cancellation, grubbs, rosner, input.Sources, portableOutlierAlpha))
                    Case AssumptionReportKind.Homogeneity
                        If options.Homogeneity <> HomogeneityMethods.None Then
                            tables.Add(Homogeneity(groups, options.Homogeneity, cancellation, If(portableInference, issues, Nothing)))
                        End If
                        If cochranC IsNot Nothing Then tables.AddRange(cochranC.Tables)
                    Case AssumptionReportKind.Descriptive
                        tables.Add(Descriptive(groups, names, options.Statistics, cancellation, originalBoxInput, options.IncludeBoxSummary, box))
                    Case AssumptionReportKind.Symmetry
                        tables.Add(Symmetry(groups, names, options.Symmetry, cancellation, If(portableInference, issues, Nothing)))
                End Select
                If tables.Count > 0 Then stages.Add(AssumptionOutputStage.PrimaryTable)
                If options.IncludeDescriptive AndAlso options.Kind <> AssumptionReportKind.Descriptive Then
                    tables.Add(Descriptive(groups, names, Nothing, cancellation, originalBoxInput, False, box))
                    stages.Add(AssumptionOutputStage.DescriptiveTable)
                End If
                If options.IncludeBoxSummary Then stages.Add(AssumptionOutputStage.WindowsBoxSummaryAndChart)
                For t = 0 To tables.Count - 1
                    Dim model = tables(t).ToArtifact(t).Model
                    For r = 0 To model.RowCount - 1
                        For c = 0 To model.ColumnCount - 1
                            If TypeOf model.Values(r, c) Is Double Then
                                Dim value = CDbl(model.Values(r, c))
                                If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then
                                    Issue(issues, "ASSUMPTION_UNDEFINED_RESULT", SpreadsheetValidationSeverity.Warning,
                                          "Core returned an undefined or nonfinite value; the legacy cell is retained.",
                                          String.Format(Globalization.CultureInfo.InvariantCulture, "tables[{0}].cells[{1},{2}]", t, r, c))
                                End If
                            End If
                        Next
                    Next
                Next
                cancellation.ThrowIfCancellationRequested()
                If stages.Count = 0 Then Issue(issues, "ASSUMPTION_NO_OUTPUT", SpreadsheetValidationSeverity.Information, "No report selected.", "options")
            Catch ex As OperationCanceledException
                failure = ex
                Issue(issues, "ASSUMPTION_CANCELLED", SpreadsheetValidationSeverity.Error, "Report cancelled.", "report")
            Catch ex As Exception
                failure = ex
                Issue(issues, "ASSUMPTION_CORE_FAILURE", SpreadsheetValidationSeverity.Error, ex.Message, "report")
            End Try
            If failure IsNot Nothing Then
                tables.Clear()
                stages.Clear()
            End If
            Return New AssumptionReportResult(tables, issues, stages, groups, failure, cochranC, ks,
                                             grubbs.AsReadOnly(), If(failure Is Nothing, box, Nothing), rosner.AsReadOnly())
        End Function

        Private Shared Sub Validate(input As AssumptionReportInput, options As AssumptionReportOptions, groups As Double()(), names As String(), issues As List(Of SpreadsheetValidationIssue))
            If options Is Nothing OrElse Not [Enum].IsDefined(GetType(AssumptionReportKind), options.Kind) Then
                Issue(issues, "ASSUMPTION_OPTIONS", SpreadsheetValidationSeverity.Error, "A supported report kind is required.", "options.kind")
                Return
            End If
            If Not [Enum].IsDefined(GetType(AssumptionOutlierMethod), options.OutlierMethod) OrElse
               Not [Enum].IsDefined(GetType(AssumptionSymmetryMethod), options.Symmetry) OrElse
               (CInt(options.Homogeneity) And Not CInt(HomogeneityMethods.All)) <> 0 Then
                Issue(issues, "ASSUMPTION_OPTIONS", SpreadsheetValidationSeverity.Error, "Unsupported method option.", "options.method")
            End If
            If options.Alpha <= 0D OrElse options.Alpha >= 1D Then Issue(issues, "ASSUMPTION_ALPHA", SpreadsheetValidationSeverity.Error, "Alpha must be between zero and one.", "options.alpha")
            If groups Is Nothing OrElse names Is Nothing OrElse groups.Length = 0 OrElse groups.Length <> names.Length Then
                Issue(issues, "ASSUMPTION_SHAPE", SpreadsheetValidationSeverity.Error, "Named numeric groups are required.", "input.groups")
                Return
            End If
            For g = 0 To groups.Length - 1
                If groups(g) Is Nothing OrElse groups(g).Length = 0 Then
                    Issue(issues, "ASSUMPTION_EMPTY_GROUP", SpreadsheetValidationSeverity.Error, "An observation is required.", "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "]")
                    Continue For
                End If
                For r = 0 To groups(g).Length - 1
                    If Double.IsNaN(groups(g)(r)) OrElse Double.IsInfinity(groups(g)(r)) Then
                        Dim groupIndex = g, observationIndex = r
                        Dim src = input.Sources.FirstOrDefault(Function(s) s IsNot Nothing AndAlso s.GroupIndex = groupIndex AndAlso s.ObservationIndex = observationIndex)
                        issues.Add(New SpreadsheetValidationIssue("ASSUMPTION_NONFINITE", SpreadsheetValidationSeverity.Error, "A finite numeric observation is required.",
                            "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "][" & r.ToString(Globalization.CultureInfo.InvariantCulture) & "]",
                            If(src Is Nothing, 0, Math.Max(0, src.SelectedRow)), If(src Is Nothing, 0, Math.Max(0, src.SelectedColumn)), If(src Is Nothing, 0, Math.Max(0, src.WorksheetRow)), If(src Is Nothing, 0, Math.Max(0, src.WorksheetColumn))))
                    End If
                Next
            Next
            For Each src In input.Sources
                If src Is Nothing OrElse src.GroupIndex < 0 OrElse src.GroupIndex >= groups.Length OrElse groups(src.GroupIndex) Is Nothing OrElse
                   src.ObservationIndex < 0 OrElse src.ObservationIndex >= groups(src.GroupIndex).Length OrElse
                   src.SelectedRow < 0 OrElse src.SelectedColumn < 0 OrElse src.WorksheetRow < 0 OrElse src.WorksheetColumn < 0 Then
                    Issue(issues, "ASSUMPTION_SOURCE_MAP", SpreadsheetValidationSeverity.Error, "Source mapping is outside the original observations.", "input.sources")
                End If
            Next
            If input.Sources.Where(Function(s) s IsNot Nothing).GroupBy(Function(s) Tuple.Create(s.GroupIndex, s.ObservationIndex)).Any(Function(s) s.Count() > 1) Then
                Issue(issues, "ASSUMPTION_SOURCE_MAP", SpreadsheetValidationSeverity.Error, "An original observation has duplicate source mappings.", "input.sources")
            End If
        End Sub

        Private Shared Sub Issue(issues As List(Of SpreadsheetValidationIssue), code As String, severity As SpreadsheetValidationSeverity, message As String, field As String)
            issues.Add(New SpreadsheetValidationIssue(code, severity, message, field))
        End Sub

        Private Shared Function Normality(groups As Double()(), names As String(), issues As List(Of SpreadsheetValidationIssue),
                                          token As CancellationToken, Optional isolateLegacyFailure As Boolean = False) As AssumptionTableSpecification
            Dim methods = NormalityReportEligibility.Methods
            Dim body(methods.Last().ProbabilityBodyRow - 1, groups.Length) As Object
            Dim pvalues As New List(Of ResultTableCellAddress)
            For Each method In methods
                Dim row = method.FirstBodyIndex
                body(row, 0) = method.Heading
                body(row + 1, 0) = method.StatisticLabel
                body(row + 2, 0) = method.ProbabilityLabel
            Next
            For g = 0 To groups.Length - 1
                token.ThrowIfCancellationRequested()
                Dim field = "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "]"
                If isolateLegacyFailure Then
                    Dim local As New List(Of SpreadsheetValidationIssue)
                    Try
                        PutLegacyNormality(groups, g, body, local, token)
                        For Each item In local
                            Issue(issues, item.Code, item.Severity, item.Message, field)
                        Next
                    Catch ex As OperationCanceledException
                        Throw
                    Catch ex As Exception
                        For row = 0 To NormalityReportEligibility.AndersonMethod.ProbabilityBodyRow - 1
                            body(row, g + 1) = "Unavailable: legacy normality computation failed for this group; independent KS report retained."
                        Next
                        Issue(issues, "KS_LEGACY_NORMALITY_UNAVAILABLE", SpreadsheetValidationSeverity.Warning,
                              "Legacy normality group failed; no numerical repair/calibration is inferred. KS and other groups are independent.", field)
                    End Try
                Else
                    PutLegacyNormality(groups, g, body, issues, token)
                End If

                Dim fitted = FittedNormalTests.Run(groups(g), token)
                PutFittedNormality(body, g + 1, NormalityReportEligibility.ShapiroFranciaMethod, fitted.ShapiroFrancia, issues, field)
                PutFittedNormality(body, g + 1, NormalityReportEligibility.CramerVonMisesMethod, fitted.CramerVonMises, issues, field)
                'Addresses describe report positions. Writers interpret and highlight numeric probabilities only.
                For Each method In methods
                    pvalues.Add(New ResultTableCellAddress(method.ProbabilityBodyRow, g + 2))
                Next
            Next
            Return New AssumptionTableSpecification(body, {New String() {"Normality Tests"}.Concat(names).ToArray()}, pvalues:=pvalues)
        End Function

        Private Shared Function NormalityKsSelected(groups As Double()(), names As String(), issues As List(Of SpreadsheetValidationIssue),
                                                     token As CancellationToken) As AssumptionTableSpecification
            Return Normality(groups, names, issues, token, isolateLegacyFailure:=True)
        End Function

        Private Shared Sub PutFittedNormality(body As Object(,), col As Integer, method As NormalityReportMethod,
                                              result As FittedNormalTestResult, issues As List(Of SpreadsheetValidationIssue), field As String)
            Const limitText As String = "p < 7.37 × 10⁻¹⁰ (approximation limit)"
            Const tieText As String = "Ties retained; p-value calibration assumes a continuous normal population."
            Dim row = method.FirstBodyIndex
            Dim path = field & "." & method.Key
            Dim diagnostic As String
            Select Case result.Status
                Case FittedNormalTestStatus.Inapplicable
                    Dim size = If(method.Maximum = Integer.MaxValue, "n ≥ " & method.Minimum.ToString(Globalization.CultureInfo.InvariantCulture),
                                  method.Minimum.ToString(Globalization.CultureInfo.InvariantCulture) & " ≤ n ≤ " & method.Maximum.ToString(Globalization.CultureInfo.InvariantCulture))
                    diagnostic = "Unavailable: requires " & size & "."
                    PutNA(body, row, col, diagnostic)
                    Issue(issues, "NORMALITY_TEST_NOT_APPLICABLE", SpreadsheetValidationSeverity.Information, diagnostic, path)
                    Return
                Case FittedNormalTestStatus.ConstantSample
                    diagnostic = "Unavailable: all admitted observations are equal."
                Case FittedNormalTestStatus.InvalidInput
                    diagnostic = "Unavailable: finite observations are required."
                Case FittedNormalTestStatus.StatisticUnavailable
                    diagnostic = "Unavailable: statistic could not be represented safely."
                Case FittedNormalTestStatus.ApproximationLimit
                    diagnostic = limitText
                Case FittedNormalTestStatus.CalibrationUnavailable
                    diagnostic = "Unavailable: fitted-normal approximation numerical domain."
                Case Else
                    diagnostic = Nothing
            End Select

            body(row, col) = If(result.HasTies AndAlso result.Statistic.HasValue, tieText, String.Empty)
            body(row + 1, col) = If(result.Statistic.HasValue, CType(result.Statistic.Value, Object), diagnostic)
            body(row + 2, col) = If(result.Probability.HasValue, CType(result.Probability.Value, Object), diagnostic)
            If result.HasTies AndAlso result.Statistic.HasValue Then
                Issue(issues, "NORMALITY_TEST_TIES", SpreadsheetValidationSeverity.Warning, tieText, path)
            End If
            If diagnostic IsNot Nothing Then
                Dim code = If(result.Status = FittedNormalTestStatus.ApproximationLimit, "NORMALITY_CVM_APPROXIMATION_LIMIT", "NORMALITY_TEST_UNAVAILABLE")
                Issue(issues, code, SpreadsheetValidationSeverity.Warning, diagnostic, path)
            End If
        End Sub

        Private Shared Sub PutLegacyNormality(groups As Double()(), g As Integer, body As Object(,),
                                              issues As List(Of SpreadsheetValidationIssue), token As CancellationToken)
            Dim eligible As New NormalityReportEligibility(groups(g).Length)
            Dim swMethod = NormalityReportEligibility.ShapiroMethod
            Dim swRow = swMethod.FirstBodyIndex
            Dim daRow = NormalityReportEligibility.DAgostinoMethod.FirstBodyIndex
            Dim adRow = NormalityReportEligibility.AndersonMethod.FirstBodyIndex
            Dim errorText As String = Nothing 'fresh per group; never shared diagnostic state
            If eligible.Shapiro Then
                Dim current = groups(g)
                Dim swResult = CoreTest(Function() Global.BESHStatNG.Core.assumptions.ShapiroWilk(current, errorText), issues, g, "shapiro", allowUnavailable:=True)
                If swResult Is Nothing OrElse Double.IsNaN(swResult.TestStatistics1) OrElse Double.IsInfinity(swResult.TestStatistics1) OrElse
                   Double.IsNaN(swResult.Pvalue) OrElse Double.IsInfinity(swResult.Pvalue) Then
                    PutNA(body, swRow, g + 1, "Unavailable: Shapiro-Wilk sample has no certified statistic or probability.")
                    Issue(issues, "NORMALITY_SW_UNAVAILABLE", SpreadsheetValidationSeverity.Warning,
                          If(String.IsNullOrWhiteSpace(errorText), "Shapiro-Wilk returned unavailable; no statistic, probability or decision is inferred.", errorText),
                          "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].shapiro")
                Else
                    PutTest(body, swRow, g + 1, swResult)
                End If
            Else
                Dim message = String.Format(Globalization.CultureInfo.InvariantCulture,
                                            "Unavailable: Shapiro–Wilk requires {0:N0} to {1:N0} observations.",
                                            swMethod.Minimum, swMethod.Maximum)
                PutNA(body, swRow, g + 1, message)
                Issue(issues, "NORMALITY_SW_NOT_APPLICABLE", SpreadsheetValidationSeverity.Information,
                      message, "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].shapiro")
            End If
            If eligible.DAgostino Then
                Dim current = groups(g)
                Dim daResult = CoreTest(Function() Global.BESHStatNG.Core.assumptions.DAgostino(current, errorText), issues, g, "dagostino")
                If Double.IsNaN(daResult.TestStatistics1) OrElse Double.IsInfinity(daResult.TestStatistics1) OrElse
                   Double.IsNaN(daResult.Pvalue) OrElse Double.IsInfinity(daResult.Pvalue) Then
                    PutNA(body, daRow, g + 1, "Unavailable: D'Agostino numerical domain or normalization loss.")
                    Issue(issues, "NORMALITY_DA_NUMERICAL_UNAVAILABLE", SpreadsheetValidationSeverity.Warning,
                          "D'Agostino returned unavailable; no finite statistic, probability or decision is inferred.",
                          "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].dagostino")
                Else
                    PutTest(body, daRow, g + 1, daResult)
                End If
            Else
                PutNA(body, daRow, g + 1, "NA n<9")
                Issue(issues, "NORMALITY_DA_NOT_APPLICABLE", SpreadsheetValidationSeverity.Information, "NA n<9", "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].dagostino")
            End If
            If eligible.AndersonDarling Then
                Dim current = groups(g)
                Dim adResult = CoreTest(Function() Global.BESHStatNG.Core.assumptions.AndersonDarlingTEST(current), issues, g, "anderson")
                token.ThrowIfCancellationRequested()
                'This existing group-header cell makes the Core qualification visible
                'in the existing Anderson–Darling block.
                body(adRow, g + 1) = If(adResult.strSpecialInformation, String.Empty)
                If Double.IsNaN(adResult.TestStatistics1) OrElse Double.IsInfinity(adResult.TestStatistics1) Then
                    body(adRow + 1, g + 1) = "Unavailable: fitted-normal AD statistic numerical domain."
                    body(adRow + 2, g + 1) = "Unavailable: AD statistic is unavailable."
                    Issue(issues, "NORMALITY_AD_STATISTIC_UNAVAILABLE", SpreadsheetValidationSeverity.Warning,
                          If(String.IsNullOrWhiteSpace(adResult.strSpecialInformation), "No finite AD statistic is certified for this input.", adResult.strSpecialInformation),
                          "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].anderson")
                Else
                    body(adRow + 1, g + 1) = adResult.TestStatistics1
                    'Ties qualify the admitted observations even when numeric calibration is unavailable.
                    'Use the actual values, not diagnostic-string parsing or a new decision policy.
                    If current.Distinct().Count() < current.Length Then
                        Issue(issues, "NORMALITY_AD_TIES", SpreadsheetValidationSeverity.Warning, adResult.strSpecialInformation,
                              "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].anderson")
                    End If
                    If Double.IsNaN(adResult.Pvalue) OrElse Double.IsInfinity(adResult.Pvalue) OrElse adResult.Pvalue < 0.0R OrElse adResult.Pvalue > 1.0R Then
                        body(adRow + 2, g + 1) = If(String.IsNullOrWhiteSpace(adResult.strSpecialInformation),
                            "Unavailable: fitted-normal AD approximation numerical domain.", adResult.strSpecialInformation)
                        Issue(issues, "NORMALITY_AD_CALIBRATION_UNAVAILABLE", SpreadsheetValidationSeverity.Warning,
                              CStr(body(adRow + 2, g + 1)), "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].anderson")
                    Else
                        body(adRow + 2, g + 1) = adResult.Pvalue
                    End If
                End If
            Else
                PutNA(body, adRow, g + 1, "Unavailable: fitted-normal AD requires 8 <= n <= 8192.")
                Issue(issues, "NORMALITY_AD_NOT_APPLICABLE", SpreadsheetValidationSeverity.Warning,
                      "Fitted-normal AD requires 8 <= n <= 8192; no statistic, approximate p-value or decision is available.",
                      "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].anderson")
            End If
        End Sub

        Private Shared Function CoreTest(compute As Func(Of TestResult), issues As List(Of SpreadsheetValidationIssue), group As Integer, method As String,
                                         Optional allowUnavailable As Boolean = False) As TestResult
            Try
                Dim result = compute()
                If result Is Nothing AndAlso Not allowUnavailable Then Throw New NullReferenceException()
                Return result
            Catch ex As Exception
                Issue(issues, "ASSUMPTION_METHOD_FAILURE", SpreadsheetValidationSeverity.Error, ex.Message,
                      "groups[" & group.ToString(Globalization.CultureInfo.InvariantCulture) & "]." & method)
                Throw
            End Try
        End Function

        Private Shared Sub PutNA(body As Object(,), row As Integer, col As Integer, value As String)
            For r = row To row + 2
                body(r, col) = value
            Next
        End Sub
        Private Shared Sub PutTest(body As Object(,), row As Integer, col As Integer, result As TestResult)
            'Only an available owning result reaches the numeric report cells.
            body(row, col) = ""
            body(row + 1, col) = result.TestStatistics1
            body(row + 2, col) = result.Pvalue
        End Sub

        Private Shared Function Descriptive(groups As Double()(), names As String(), statistics As IReadOnlyList(Of String), token As CancellationToken,
                                            original As AssumptionReportInput, boxRequested As Boolean, ByRef box As BoxPlotSeriesData) As AssumptionTableSpecification
            Dim body As Object(,) = Nothing
            Dim selected = If(statistics Is Nothing, Nothing, statistics.ToList())
            Dim shapiro = selected Is Nothing OrElse selected.Any(Function(key) String.Equals(key, "swstat", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(key, "swpvalue", StringComparison.OrdinalIgnoreCase))
            Dim boxSorted As Double()() = Nothing
            Dim summaries = ComputeDescriptiveSummaries(groups, shapiro, token, boxRequested, boxSorted)
            For g = 0 To groups.Length - 1
                token.ThrowIfCancellationRequested()
                Dim column = summaries(g).wrapSelf(g = 0, selected)
                body = If(g = 0, column, Global.BESHStatNG.Core.DataManagement.ArrayUtilities.VerticalStackArrays(body, column))
            Next
            If boxRequested Then
                token.ThrowIfCancellationRequested()
                box = BoxPlotDataCore.FromDescriptive(original.Groups, boxSorted, names, summaries)
            End If
            Dim pvalues As New List(Of ResultTableCellAddress)
            For row = 0 To body.GetLength(0) - 1
                If String.Equals(TryCast(body(row, 0), String), "Two-sided p-value", StringComparison.OrdinalIgnoreCase) Then
                    For col = 1 To body.GetLength(1) - 1
                        pvalues.Add(New ResultTableCellAddress(row + 1, col + 1))
                    Next
                End If
            Next
            Return New AssumptionTableSpecification(body, {New String() {""}.Concat(names).ToArray()}, title:="Descriptive Statistics", pvalues:=pvalues)
        End Function

        'The standalone caller has already validated this immutable admitted input.
        'Obtain the same box facts without publishing a table or running normality.
        Friend Shared Function PrepareDescriptiveBox(input As AssumptionReportInput, cancellation As CancellationToken) As BoxPlotSeriesData
            cancellation.ThrowIfCancellationRequested()
            Dim sorted As Double()() = Nothing
            Dim summaries = ComputeDescriptiveSummaries(input.Groups, False, cancellation, True, sorted)
            cancellation.ThrowIfCancellationRequested()
            Return BoxPlotDataCore.FromDescriptive(input.Groups, sorted, input.Names, summaries)
        End Function

        Private Shared Function ComputeDescriptiveSummaries(groups As Double()(), shapiro As Boolean, token As CancellationToken,
                                                            boxRequested As Boolean, ByRef boxSorted As Double()()) As DescriptiveStat()
            Dim summaries(groups.Length - 1) As DescriptiveStat
            ReDim boxSorted(groups.Length - 1)
            For g = 0 To groups.Length - 1
                token.ThrowIfCancellationRequested()
                Dim ds As New DescriptiveStat(groups(g))
                If boxRequested Then
                    boxSorted(g) = ds.ComputeForBox(shapiro)
                Else
                    ds.compute(shapiro)
                End If
                summaries(g) = ds
            Next
            Return summaries
        End Function

        Private Shared Function Homogeneity(groups As Double()(), selected As HomogeneityMethods, token As CancellationToken,
                                            portableIssues As List(Of SpreadsheetValidationIssue)) As AssumptionTableSpecification
            Dim body As Object(,) = Nothing
            Dim pvalues As New List(Of ResultTableCellAddress)
            For Each method In {HomogeneityMethods.FlignerKilleen, HomogeneityMethods.LeveneMedian, HomogeneityMethods.SquaredRanks, HomogeneityMethods.Bartlett}
                If (selected And method) = 0 Then Continue For
                token.ThrowIfCancellationRequested()
                Dim calculate As Func(Of Double()(), TestResult), label As String
                Select Case method
                    Case HomogeneityMethods.FlignerKilleen
                        calculate = AddressOf Global.BESHStatNG.Core.assumptions.FlignerKilleenTEST : label = "Fligner-Killeen"
                    Case HomogeneityMethods.LeveneMedian
                        calculate = Function(samples) Global.BESHStatNG.Core.assumptions.LeveneTEST(samples, True) : label = "Levene"
                    Case HomogeneityMethods.SquaredRanks
                        calculate = AddressOf Global.BESHStatNG.Core.assumptions.SquaredRanksTestVARIANCE : label = "Squared Ranks"
                    Case Else
                        calculate = AddressOf Global.BESHStatNG.Core.assumptions.BartlettTEST : label = "Bartlett"
                End Select
                Dim statistic As Object = Nothing, probability As Object = Nothing
                Dim result As TestResult = Nothing
                If portableIssues Is Nothing Then
                    result = calculate(groups)
                    statistic = result.TestStatistics1
                    probability = result.Pvalue
                Else
                    Dim reason As String = Nothing
                    If groups.Length < 2 Then
                        reason = "At least two independent groups are required."
                    ElseIf method = HomogeneityMethods.Bartlett AndAlso groups.Any(Function(g) g.Length < 2 OrElse g.All(Function(x) x = g(0))) Then
                        reason = "Bartlett requires at least two observations and positive variance in each group."
                    ElseIf method = HomogeneityMethods.LeveneMedian AndAlso groups.All(Function(g) g.Length = 1) Then
                        reason = "Levene requires residual degrees of freedom."
                    End If
                    If reason Is Nothing Then
                        Try
                            result = calculate(groups)
                        Catch ex As ArithmeticException
                            reason = "The calculation exceeded representable numerical limits."
                        End Try
                    End If
                    ProjectInference(result, reason, label, "options." & method.ToString(), portableIssues, statistic, probability)
                End If
                Dim block As Object(,)
                If method = HomogeneityMethods.Bartlett Then
                    Dim df As Object = Nothing
                    If statistic IsNot Nothing AndAlso result.DF1 > 0 Then df = result.DF1
                    block = {{label, ""}, {"K-squared", statistic}, {"df", df}, {"P-value", probability}}
                Else
                    block = {{label, ""}, {"Test statistics", statistic}, {"P-value", probability}}
                End If
                body = If(body Is Nothing, block, Global.BESHStatNG.Core.DataManagement.ArrayUtilities.HorizontalStackArrays(body, block))
                pvalues.Add(New ResultTableCellAddress(body.GetLength(0), 2))
            Next
            Return New AssumptionTableSpecification(body, {New String() {"Homogeneity of Variances", ""}}, pvalues:=pvalues)
        End Function

        Private Shared Function Outliers(groups As Double()(), names As String(), options As AssumptionReportOptions,
                                         issues As List(Of SpreadsheetValidationIssue), token As CancellationToken,
                                         grubbs As List(Of GrubbsGroupResult), rosner As List(Of RosnerGroupResult),
                                         sources As IReadOnlyList(Of UnivariateObservationSource), portableAlpha As Double?) As AssumptionTableSpecification
            Dim body As Object(,) = Nothing, left As String() = Nothing
            Dim alpha = If(portableAlpha, CDbl(options.Alpha))
            Dim alphaCell = If(portableAlpha.HasValue, CObj(alpha), CObj(options.Alpha))
            If options.OutlierMethod = AssumptionOutlierMethod.Grubbs Then
                ReDim body(3, groups.Length - 1)
                left = {"Sample", "Alpha", "Critical Test Statistic", "Sample Test Statistic", "Result"}
            ElseIf options.OutlierMethod = AssumptionOutlierMethod.Rosner Then
                ReDim body(12, groups.Length - 1)
                left = {"Sample", "Alpha", "Number of Outliers"}
            End If
            For g = 0 To groups.Length - 1
                token.ThrowIfCancellationRequested()
                Dim index = g
                If options.OutlierMethod = AssumptionOutlierMethod.Grubbs Then
                    Dim sample = groups(g)
                    Dim tooSmall = portableAlpha.HasValue AndAlso sample.Length < 3
                    Dim detailed As GrubbsResult
                    If tooSmall Then
                        Dim reason = "Grubbs requires at least three admitted observations."
                        detailed = New GrubbsResult(sample, sample.Average(), Double.NaN, Double.NaN, Double.NaN,
                                                    alpha, Array.Empty(Of Integer)(), reason, "")
                        Issue(issues, "GRUBBS_NOT_APPLICABLE", SpreadsheetValidationSeverity.Warning, reason,
                              "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "].grubbs")
                    Else
                        detailed = Global.BESHStatNG.Core.assumptions.GrubbsDetailed(sample, alpha)
                    End If
                    grubbs.Add(New GrubbsGroupResult(g, names(g), detailed, sources.Where(Function(source) source.GroupIndex = index)))
                    Dim result = detailed.ToLegacyResult()
                    body(0, g) = alphaCell
                    If Not tooSmall Then
                        body(1, g) = result.TestStatistics1
                        body(2, g) = result.TestStatistics2
                    End If
                    body(3, g) = result.strSpecialInformation
                ElseIf options.OutlierMethod = AssumptionOutlierMethod.Rosner Then
                    Dim detailed = Global.BESHStatNG.Core.assumptions.RosnerDetailed(groups(g), alpha)
                    rosner.Add(New RosnerGroupResult(g, names(g), detailed,
                                                    sources.Where(Function(source) source IsNot Nothing AndAlso source.GroupIndex = index)))
                    body(0, g) = alphaCell
                    body(1, g) = If(portableAlpha.HasValue AndAlso Not detailed.StatisticAvailable,
                                    CObj("Unavailable"), CObj(detailed.RejectedCount))
                    body(2, g) = "List of Outliers:"
                    For r = 0 To detailed.RejectedCount - 1
                        body(r + 3, g) = detailed.Steps(r).Value
                    Next
                    RosnerDiagnostics(detailed, g, issues)
                End If
            Next
            Return New AssumptionTableSpecification(body, {names}, left:=left, adjust:=True)
        End Function

        Private Shared Sub RosnerDiagnostics(result As RosnerResult, groupIndex As Integer,
                                             issues As List(Of SpreadsheetValidationIssue))
            Dim path = "groups[" & groupIndex.ToString(Globalization.CultureInfo.InvariantCulture) & "].rosner"
            If result.SmallSampleWarning Then
                Issue(issues, "ROSNER_SMALL_SAMPLE", SpreadsheetValidationSeverity.Warning,
                      "Interpret the Rosner test with caution for samples below 25 observations.", path)
            End If
            Select Case result.Termination
                Case RosnerTermination.InsufficientSample
                    Issue(issues, "ROSNER_NOT_APPLICABLE", SpreadsheetValidationSeverity.Warning,
                          "The Rosner test requires at least 15 admitted observations.", path)
                Case RosnerTermination.InvalidAlpha
                    Issue(issues, "ROSNER_INVALID_ALPHA", SpreadsheetValidationSeverity.Warning,
                          "The Rosner test requires a significance level strictly between zero and one.", path)
                Case RosnerTermination.NonfiniteSample
                    Issue(issues, "ROSNER_NONFINITE_SAMPLE", SpreadsheetValidationSeverity.Warning,
                          "The Rosner test requires finite sample values.", path)
                Case RosnerTermination.ExhaustedVariance
                    Issue(issues, "ROSNER_VARIANCE_EXHAUSTED",
                          If(result.StatisticAvailable, SpreadsheetValidationSeverity.Information, SpreadsheetValidationSeverity.Warning),
                          "No further Rosner step can be evaluated because the remaining sample has zero variance.", path)
                Case RosnerTermination.NumericalFailure
                    Issue(issues, "ROSNER_NUMERICAL_FAILURE", SpreadsheetValidationSeverity.Warning,
                          "No further Rosner step can be evaluated because its statistics are outside the supported numeric range.", path)
            End Select
        End Sub

        Private Shared Function Symmetry(groups As Double()(), names As String(), method As AssumptionSymmetryMethod, token As CancellationToken,
                                         portableIssues As List(Of SpreadsheetValidationIssue)) As AssumptionTableSpecification
            Dim label = If(method = AssumptionSymmetryMethod.MiaoGelGastwirth, "Miao-Gel-Gastwirth", "Cabilio-Masaro")
            Dim body(1, groups.Length - 1) As Object
            Dim pvalues As New List(Of ResultTableCellAddress)
            For g = 0 To groups.Length - 1
                token.ThrowIfCancellationRequested()
                If portableIssues Is Nothing Then
                    Dim legacy = Global.BESHStatNG.Core.assumptions.SymmetryTest(groups(g), label)
                    body(0, g) = legacy.TestStatistics1
                    body(1, g) = legacy.Pvalue
                Else
                    Dim sample = groups(g)
                    Dim result As TestResult = Nothing
                    Dim reason As String = Nothing
                    Try
                        result = Global.BESHStatNG.Core.assumptions.SymmetryTest(sample, label)
                    Catch ex As ArithmeticException
                        reason = "The calculation exceeded representable numerical limits."
                    End Try
                    Dim field = "groups[" & g.ToString(Globalization.CultureInfo.InvariantCulture) & "]"
                    ProjectInference(result, reason, names(g), field, portableIssues, body(0, g), body(1, g))
                    If TypeOf body(0, g) Is Double AndAlso sample.All(Function(value) value = sample(0)) Then
                        Issue(portableIssues, "ASSUMPTION_SYMMETRY_ZERO_DISPERSION", SpreadsheetValidationSeverity.Warning,
                              names(g) & ": the legacy zero-dispersion convention reports statistic 0 and p-value 1.", field)
                    End If
                End If
                pvalues.Add(New ResultTableCellAddress(2, g + 1))
            Next
            Dim first(names.Length - 1) As String
            first(0) = label
            Return New AssumptionTableSpecification(body, {first, names}, left:={"Asymetry test", "Test Statistic", "Two-sided P-value"}, pvalues:=pvalues)
        End Function

        Private Shared Sub ProjectInference(result As TestResult, reason As String, label As String, field As String,
                                            issues As List(Of SpreadsheetValidationIssue), ByRef statistic As Object, ByRef probability As Object)
            If reason Is Nothing AndAlso result IsNot Nothing AndAlso
               Not Double.IsNaN(result.TestStatistics1) AndAlso Not Double.IsInfinity(result.TestStatistics1) AndAlso
               result.Pvalue >= 0.0R AndAlso result.Pvalue <= 1.0R Then
                statistic = result.TestStatistics1
                probability = result.Pvalue
                Return
            End If
            Dim message = If(reason, "The statistic or probability is undefined for the admitted observations.")
            Issue(issues, "ASSUMPTION_INFERENCE_UNAVAILABLE", SpreadsheetValidationSeverity.Warning, label & ": " & message, field)
            statistic = Nothing
            probability = Nothing
        End Sub

        ''' <summary>Maps already computed host box statistics; no Tukey/plot calculations or rendering.</summary>
        Public Shared Function BoxSummary(names As String(), q1 As Double(), medians As Double(), q3 As Double(), small As Long(), big As Long()) As AssumptionTableSpecification
            If names Is Nothing OrElse q1 Is Nothing OrElse medians Is Nothing OrElse q3 Is Nothing OrElse small Is Nothing OrElse big Is Nothing OrElse
               {q1.Length, medians.Length, q3.Length, small.Length, big.Length}.Any(Function(n) n <> names.Length) Then Throw New ArgumentException("Box summary dimensions must match.")
            Dim body(names.Length - 1, 5) As Object
            For g = 0 To names.Length - 1
                body(g, 0) = names(g) : body(g, 1) = q1(g) : body(g, 2) = medians(g) : body(g, 3) = q3(g) : body(g, 4) = small(g) : body(g, 5) = big(g)
            Next
            Return New AssumptionTableSpecification(body, {New String() {"Groups", "Q1", "Median", "Q3", "Outliers small", "Outliers big"}})
        End Function
    End Class
