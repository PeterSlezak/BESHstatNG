Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core.Multivariate

Public NotInheritable Class PcoaWorksheetContract
    Public Const MaximumSpillCells As Integer = 70000

    Public Shared Function ReadOptions(mode As SpreadsheetCellValue, dimensions As SpreadsheetCellValue,
                                correction As SpreadsheetCellValue, metric As SpreadsheetCellValue,
                                standardize As SpreadsheetCellValue, layout As SpreadsheetCellValue,
                                minkowskiP As SpreadsheetCellValue, missing As SpreadsheetCellValue,
                                warnNegative As SpreadsheetCellValue) As PcoaAnalysisOptions
        Dim selected As New PcoaAnalysisOptions With {
            .Mode = ParseChoice(mode, PcoaInputMode.Distance, "inputMode"),
            .Layout = ParseChoice(layout, PcoaInputLayout.None, "layout"),
            .Correction = ParseChoice(correction, PcoaCorrection.None, "correction")}
        If Not PcoaApplicationService.IsBlank(dimensions) Then
            selected.Dimensions = If(dimensions.Kind = SpreadsheetCellKind.Text AndAlso
                String.Equals(TextToken(dimensions, "dimensions"), "all", StringComparison.Ordinal),
                0.0, Number(dimensions, "dimensions"))
        End If
        If selected.Mode <> PcoaInputMode.Raw AndAlso
            (Not PcoaApplicationService.IsBlank(metric) OrElse Not PcoaApplicationService.IsBlank(standardize) OrElse
             Not PcoaApplicationService.IsBlank(minkowskiP) OrElse Not PcoaApplicationService.IsBlank(missing)) Then
            Throw New ArgumentException("Distance definition, scaling and missing-value switches require raw mode.")
        End If
        If Not PcoaApplicationService.IsBlank(metric) Then
            Select Case TextToken(metric, "metric")
                Case "chebyshev"
                    selected.Metric = PcoaMetric.Maximum
                Case "jaccard"
                    selected.Metric = PcoaMetric.Binary
                Case "bray-curtis"
                    selected.Metric = PcoaMetric.BrayCurtis
                Case Else
                    selected.Metric = ParseChoice(metric, PcoaMetric.Euclidean, "metric")
            End Select
        End If
        selected.Standardize = ReadSwitch(standardize, False, "standardize")
        If Not PcoaApplicationService.IsBlank(minkowskiP) Then
            If selected.Metric <> PcoaMetric.Minkowski Then Throw New ArgumentException("minkowskiP requires the Minkowski metric.")
            selected.MinkowskiPower = Number(minkowskiP, "minkowskiP")
        End If
        If Not PcoaApplicationService.IsBlank(missing) Then
            Select Case TextToken(missing, "missing")
                Case "fail"
                Case "listwise"
                    selected.OmitMissing = True
                Case Else
                    Throw New ArgumentException("Choose fail or listwise for missing values.")
            End Select
        End If
        If Not PcoaApplicationService.IsBlank(warnNegative) Then
            If warnNegative.Kind = SpreadsheetCellKind.Bool Then
                selected.NegativeWarningThreshold = If(warnNegative.BooleanValue, CType(0.0, Double?), Nothing)
            Else
                selected.NegativeWarningThreshold = Number(warnNegative, "warnNegative")
            End If
        End If
        Return selected
    End Function

    Public Shared Function ReadSwitch(value As SpreadsheetCellValue, defaultValue As Boolean, role As String) As Boolean
        If PcoaApplicationService.IsBlank(value) Then Return defaultValue
        If value.Kind <> SpreadsheetCellKind.Bool Then Throw New ArgumentException($"Use TRUE or FALSE for {role}.")
        Return value.BooleanValue
    End Function

    Public Shared Function TextToken(value As SpreadsheetCellValue, role As String, Optional defaultValue As String = Nothing) As String
        If PcoaApplicationService.IsBlank(value) AndAlso defaultValue IsNot Nothing Then Return defaultValue
        If value Is Nothing OrElse value.Kind <> SpreadsheetCellKind.Text Then Throw New ArgumentException($"Enter a text option for {role}.")
        Return value.TextValue.Trim().ToLowerInvariant()
    End Function

    Private Shared Function ParseChoice(Of T As Structure)(value As SpreadsheetCellValue, defaultValue As T, role As String) As T
        If PcoaApplicationService.IsBlank(value) Then Return defaultValue
        Dim token = TextToken(value, role)
        For Each choice As T In [Enum].GetValues(GetType(T))
            If String.Equals(choice.ToString(), token, StringComparison.OrdinalIgnoreCase) Then Return choice
        Next
        Throw New ArgumentException($"Unrecognized option for {role}.")
    End Function

    Private Shared Function Number(value As SpreadsheetCellValue, role As String) As Double
        If value.Kind <> SpreadsheetCellKind.Number OrElse Double.IsNaN(value.NumberValue) OrElse Double.IsInfinity(value.NumberValue) Then
            Throw New ArgumentException($"Enter a finite number for {role}.")
        End If
        Return value.NumberValue
    End Function

    Public Shared Function Project(model As PcoaAnalysisResult, operation As String,
                            Optional choice As SpreadsheetCellValue = Nothing, Optional flags As SpreadsheetCellValue = Nothing,
                            Optional descriptors As SpreadsheetRangeData = Nothing,
                            Optional cancellation As CancellationToken = Nothing, Optional maximumCells As Long? = Nothing) As Object(,)
        If model Is Nothing Then Throw New ArgumentNullException(NameOf(model))
        cancellation.ThrowIfCancellationRequested()
        Select Case operation
            Case "summary"
                Return Summary(model, maximumCells)
            Case "eigen"
                Select Case TextToken(choice, "stage", "effective")
                    Case "effective"
                        Return Spectrum(model, False, maximumCells)
                    Case "original"
                        Return Spectrum(model, True, maximumCells)
                    Case Else
                        Throw New ArgumentException("Choose original or effective spectrum.")
                End Select
            Case "scores"
                Dim kind = TextToken(choice, "axisKind", "positive")
                If kind <> "positive" AndAlso kind <> "negative" Then Throw New ArgumentException("Choose positive or negative axes.")
                Return Scores(model, kind = "negative", ReadSwitch(flags, True, "headers"), cancellation, maximumCells)
            Case "matrix"
                Return Matrix(model, MatrixKind(choice), ReadSwitch(flags, True, "labels"), cancellation, maximumCells)
            Case "pairs"
                Return Pairs(model, cancellation, maximumCells)
            Case "vectors"
                Return Vectors(model, descriptors, ReadSwitch(flags, True, "headers"), cancellation, maximumCells)
            Case Else
                Throw New ArgumentException("Unrecognized PCoA projection.")
        End Select
    End Function

    Private Shared Function MatrixKind(choice As SpreadsheetCellValue) As PcoaMatrix
        Select Case TextToken(choice, "matrixKind")
            Case "original"
                Return PcoaMatrix.Original
            Case "effective"
                Return PcoaMatrix.Effective
            Case "b"
                Return PcoaMatrix.CenteredGram
            Case "s"
                Return PcoaMatrix.WeightedGram
            Case "centered"
                Return PcoaMatrix.CenteredSquaredDistances
            Case "weighted-centered"
                Return PcoaMatrix.WeightedCenteredSquaredDistances
            Case "fitted"
                Return PcoaMatrix.Fitted
            Case "residuals"
                Return PcoaMatrix.Residuals
            Case Else
                Throw New ArgumentException("Choose original, effective, b, s, centered, weighted-centered, fitted or residuals.")
        End Select
    End Function

    Public Shared Function Summary(model As PcoaAnalysisResult, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim fit = model.Fit
        Dim original = fit.OriginalSpectrum
        Dim effective = fit.EffectiveSpectrum
        Dim rows As New List(Of Object()) From {
            New Object() {"Field", "Value"},
            New Object() {"Input", model.Mode.ToString()},
            New Object() {"Input objects", model.InputCount},
            New Object() {"Retained objects", fit.ObjectCount},
            New Object() {"Excluded objects", model.InputCount - fit.ObjectCount},
            New Object() {"Metric", If(model.Mode = PcoaInputMode.Raw, model.Metric.ToString(), "Precomputed unsquared dissimilarities")},
            New Object() {"Raw features", model.FeatureNames.Count},
            New Object() {"Minkowski p", If(model.Mode = PcoaInputMode.Raw AndAlso model.Metric = PcoaMetric.Minkowski, CObj(model.MinkowskiPower), "Unavailable")},
            New Object() {"Sample z-scores", model.Standardized},
            New Object() {"Case weights supplied", model.Weighted},
            New Object() {"Eigenvalue units", "Squared distance × supplied case weight"},
            New Object() {"Dimension option", If(fit.DimensionOption = 0.0, "All positive axes", CObj(fit.DimensionOption))},
            New Object() {"Requested dimensions", fit.RequestedDimensions},
            New Object() {"Retained dimensions", fit.RetainedDimensions},
            New Object() {"Correction", fit.Correction.ToString()},
            New Object() {"Correction constant", fit.CorrectionConstant},
            New Object() {"Correction units", If(fit.Correction = PcoaCorrection.Lingoes, "Squared distance", "Distance")},
            New Object() {"Lingoes squared-distance addition", fit.SquaredDistanceAddition},
            New Object() {"Original material positive axes", original.PositiveCount},
            New Object() {"Original material negative axes", original.NegativeCount},
            New Object() {"Original numerical zero axes", original.ZeroCount},
            New Object() {"Original positive inertia", original.PositiveInertia},
            New Object() {"Original negative inertia magnitude", original.NegativeInertia},
            New Object() {"Original largest negative / largest positive", original.NegativeRatio},
            New Object() {"Effective material positive axes", effective.PositiveCount},
            New Object() {"Effective material negative axes", effective.NegativeCount},
            New Object() {"Effective numerical zero axes", effective.ZeroCount},
            New Object() {"Effective positive inertia", effective.PositiveInertia},
            New Object() {"Effective negative inertia magnitude", effective.NegativeInertia},
            New Object() {"Effective largest negative / largest positive", effective.NegativeRatio},
            New Object() {"GOF1 (retained / absolute inertia)", fit.Gof1},
            New Object() {"GOF2 (retained / positive inertia)", fit.Gof2}}
        If fit.RetainedDimensions < fit.RequestedDimensions Then
            rows.Add({"Warning", "The requested axis count exceeds positive rank. All available positive axes are returned."})
        End If
        If fit.SplitsTie Then rows.Add({"Warning", "Axis selection splits a tied eigenspace. The retained orientation can change under equivalent fits."})
        If fit.NormalizedInput Then rows.Add({"Warning", "Small diagonal entries were set to zero and the triangles were averaged within the distance tolerance."})
        If model.WarningThreshold.HasValue AndAlso original.NegativeCount > 0 AndAlso
            original.NegativeRatio >= model.WarningThreshold.Value Then
            rows.Add({"Warning", "The original distance geometry has material negative inertia. Inspect both spectra when using a correction."})
        End If
        For Each note In model.Validation.Issues.Where(Function(issue) issue.Code = "pcoa.omitted")
            rows.Add({If(note.WorksheetRow > 0, $"Omitted worksheet row {note.WorksheetRow}", $"Omitted selection row {note.SelectedRow}"), note.Message})
        Next
        Dim result = NewGrid(rows.Count, 2, maximumCells)
        For i = 0 To rows.Count - 1
            result(i, 0) = rows(i)(0)
            result(i, 1) = rows(i)(1)
        Next
        Return result
    End Function

    Public Shared Function Spectrum(model As PcoaAnalysisResult, original As Boolean, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim fit = model.Fit
        Dim eigen = If(original, fit.OriginalSpectrum, fit.EffectiveSpectrum)
        Dim result = NewGrid(eigen.Count + 1, 6, maximumCells)
        WriteHeader(result, {"Axis", "Eigenvalue", "Classification", "Positive share", "Cumulative positive share", "Retained"})
        Dim cumulative = 0.0
        For i = 0 To eigen.Count - 1
            result(i + 1, 0) = i + 1
            result(i + 1, 1) = eigen.Eigenvalue(i)
            Dim kind = eigen.Kind(i)
            result(i + 1, 2) = kind.ToString()
            If kind = PcoaAxisKind.Positive Then
                Dim share = eigen.PositiveShare(i)
                cumulative += share
                result(i + 1, 3) = share
                result(i + 1, 4) = cumulative
            End If
            result(i + 1, 5) = (Not original OrElse fit.CorrectionConstant = 0.0) AndAlso i < fit.RetainedDimensions
        Next
        Return result
    End Function

    Public Shared Function Scores(model As PcoaAnalysisResult, negative As Boolean, headers As Boolean,
                           cancellation As CancellationToken, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim fit = model.Fit
        Dim dimensions = If(negative, fit.EffectiveSpectrum.NegativeCount, fit.RetainedDimensions)
        If dimensions = 0 Then Return Unavailable("No material negative axes", maximumCells)
        Dim offset = If(headers, 1, 0)
        Dim result = NewGrid(fit.ObjectCount + offset, dimensions + 1, maximumCells)
        If headers Then
            result(0, 0) = "Object ID"
            For i = 1 To dimensions
                result(0, i) = If(negative, "Negative ", "Axis ") & i.ToString(CultureInfo.InvariantCulture)
            Next
        End If
        For i = 0 To fit.ObjectCount - 1
            cancellation.ThrowIfCancellationRequested()
            result(i + offset, 0) = model.Ids(i)
            For j = 0 To dimensions - 1
                result(i + offset, j + 1) = If(negative, fit.NegativeCoordinate(i, j), fit.PositiveCoordinate(i, j))
            Next
        Next
        Return result
    End Function

    Public Shared Function Matrix(model As PcoaAnalysisResult, kind As PcoaMatrix, labels As Boolean,
                           cancellation As CancellationToken, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim n = model.Fit.ObjectCount
        Dim offset = If(labels, 1, 0)
        Dim result = NewGrid(n + offset, n + offset, maximumCells)
        For i = 0 To n - 1
            cancellation.ThrowIfCancellationRequested()
            If labels Then
                result(0, i + 1) = model.Ids(i)
                result(i + 1, 0) = model.Ids(i)
            End If
            For j = 0 To n - 1
                result(i + offset, j + offset) = model.Fit.MatrixValue(kind, i, j)
            Next
        Next
        Return result
    End Function

    Public Shared Function Pairs(model As PcoaAnalysisResult, cancellation As CancellationToken, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim n = model.Fit.ObjectCount
        Dim characters As Long = 0
        For Each id In model.Ids
            Dim label = TryCast(id, String)
            If label IsNot Nothing Then characters += CLng(label.Length) * (n - 1)
        Next
        If characters > 4000000 Then Throw New ArgumentException("The complete pair table exceeds its object ID text allowance.")
        Dim result = NewGrid(CInt(CLng(n) * (n - 1) \ 2) + 1, 6, maximumCells)
        WriteHeader(result, {"Object 1", "Object 2", "Original", "Effective", "Fitted", "Residual (effective − fitted)"})
        Dim row = 1
        For i = 0 To n - 2
            cancellation.ThrowIfCancellationRequested()
            For j = i + 1 To n - 1
                result(row, 0) = model.Ids(i)
                result(row, 1) = model.Ids(j)
                result(row, 2) = model.Fit.MatrixValue(PcoaMatrix.Original, i, j)
                Dim effective = model.Fit.MatrixValue(PcoaMatrix.Effective, i, j)
                Dim fitted = model.Fit.MatrixValue(PcoaMatrix.Fitted, i, j)
                result(row, 3) = effective
                result(row, 4) = fitted
                result(row, 5) = effective - fitted
                row += 1
            Next
        Next
        Return result
    End Function

    Public Shared Function Vectors(model As PcoaAnalysisResult, descriptors As SpreadsheetRangeData, headers As Boolean,
                            cancellation As CancellationToken, Optional maximumCells As Long? = Nothing) As Object(,)
        Dim n = model.Fit.ObjectCount
        Dim offset = If(headers, 1, 0)
        Dim count = model.FeatureNames.Count
        If descriptors IsNot Nothing Then
            count = descriptors.ColumnCount
            If descriptors.RowCount <> model.InputCount + offset OrElse count < 1 OrElse count > PcoaDistances.MaximumFeatures Then
                Throw New ArgumentException("Supply descriptors in input object order with the specified header convention.")
            End If
            PcoaApplicationService.CheckBlock(descriptors)
        ElseIf count = 0 Then
            Return Unavailable("Supply aligned numeric descriptors for this distance fit.", maximumCells)
        End If
        Dim result = NewGrid(count + 1, model.Fit.RetainedDimensions + 2, maximumCells)
        result(0, 0) = "Descriptor"
        result(0, 1) = "Status"
        Dim axes(model.Fit.RetainedDimensions - 1, n - 1) As Double
        Dim x(n - 1) As Double
        Dim y(n - 1) As Double
        Dim probability(n - 1) As Double
        Dim maxWeight = 0.0
        For i = 0 To n - 1
            maxWeight = Math.Max(maxWeight, model.Weights(i))
        Next
        Dim total = 0.0
        For i = 0 To n - 1
            probability(i) = model.Weights(i) / maxWeight
            total += probability(i)
        Next
        For i = 0 To n - 1
            probability(i) /= total
        Next
        For axis = 0 To model.Fit.RetainedDimensions - 1
            result(0, axis + 2) = "Weighted Pearson correlation, axis " & (axis + 1).ToString(CultureInfo.InvariantCulture)
            For i = 0 To n - 1
                y(i) = model.Fit.PositiveCoordinate(i, axis)
            Next
            CenterUnit(y, probability)
            For i = 0 To n - 1
                axes(axis, i) = y(i)
            Next
        Next
        For j = 0 To count - 1
            cancellation.ThrowIfCancellationRequested()
            result(j + 1, 0) = If(descriptors Is Nothing, model.FeatureNames(j),
                If(headers, PcoaApplicationService.ReadLabel(descriptors, 0, j, "descriptor heading"),
                   "Descriptor " & (j + 1).ToString(CultureInfo.InvariantCulture)))
            For i = 0 To n - 1
                x(i) = If(descriptors Is Nothing, model.RawFeatures(i, j),
                          PcoaApplicationService.ReadNumber(descriptors, model.Cohort(i) + offset, j, "descriptor"))
            Next
            Dim constant = x.All(Function(value) value = x(0))
            If constant OrElse Not CenterUnit(x, probability) Then
                result(j + 1, 1) = If(constant, "Unavailable: constant descriptor", "Unavailable: unresolved descriptor variance")
                Continue For
            End If
            result(j + 1, 1) = "Available"
            For axis = 0 To model.Fit.RetainedDimensions - 1
                Dim rho = 0.0
                For i = 0 To n - 1
                    rho += probability(i) * x(i) * axes(axis, i)
                Next
                result(j + 1, axis + 2) = Math.Min(1.0, Math.Max(-1.0, rho))
            Next
        Next
        Return result
    End Function

    Private Shared Function CenterUnit(values As Double(), probability As Double()) As Boolean
        Dim scale = 0.0
        For Each value In values
            scale = Math.Max(scale, Math.Abs(value))
        Next
        If scale = 0.0 Then Return False
        Dim anchor = values(0)
        Dim mean = 0.0
        For i = 0 To values.Length - 1
            Dim delta = values(i) - anchor
            values(i) = If(Double.IsInfinity(delta), values(i) / scale - anchor / scale, delta / scale)
            mean += probability(i) * values(i)
        Next
        Dim sum = 0.0
        For i = 0 To values.Length - 1
            values(i) -= mean
            sum += probability(i) * values(i) ^ 2
        Next
        If sum <= 0.0 OrElse Double.IsNaN(sum) OrElse Double.IsInfinity(sum) Then Return False
        Dim deviation = Math.Sqrt(sum)
        For i = 0 To values.Length - 1
            values(i) /= deviation
        Next
        Return True
    End Function

    Private Shared Function Unavailable(message As String, maximumCells As Long?) As Object(,)
        Dim result = NewGrid(1, 1, maximumCells)
        result(0, 0) = message
        Return result
    End Function

    Private Shared Function NewGrid(rows As Integer, columns As Integer, maximumCells As Long?) As Object(,)
        If rows < 1 OrElse columns < 1 OrElse CLng(rows) * columns > Math.Min(maximumCells.GetValueOrDefault(MaximumSpillCells), MaximumSpillCells) Then
            Throw New OverflowException($"The PCoA output exceeds the {MaximumSpillCells} cell projection limit.")
        End If
        Return New Object(rows - 1, columns - 1) {}
    End Function

    Private Shared Sub WriteHeader(grid As Object(,), labels As String())
        For i = 0 To labels.Length - 1
            grid(0, i) = labels(i)
        Next
    End Sub
End Class
