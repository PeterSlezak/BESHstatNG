Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports System.Threading
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.WorksheetCompatibility

''' <summary>Detached prediction observations. Headers identify training predictor and offset roles.</summary>
Public NotInheritable Class RegressionPredictionRequest
    Friend Const MaximumRows As Integer = 512
    Friend Const MaximumCells As Integer = 8192
    Private ReadOnly _range As SpreadsheetRangeData

    Public Sub New(source As SpreadsheetRangeData)
        If source Is Nothing Then Throw New ArgumentNullException(NameOf(source))
        If source.RowCount < 2 OrElse source.RowCount > MaximumRows + 1 OrElse source.ColumnCount < 1 OrElse
           CLng(source.RowCount) * source.ColumnCount > MaximumCells OrElse source.Rows Is Nothing OrElse
           source.Rows.Count <> source.RowCount OrElse source.Rows.Any(Function(row) row Is Nothing OrElse row.Count <> source.ColumnCount) Then
            Throw New SpreadsheetInputValidationException(RegressionPredictionDesign.Report("regression.prediction.size",
                "Select headers and 1 to 512 prediction rows, with at most 8,192 cells.", "prediction"))
        End If
        _range = SpreadsheetSelectionTransport.Copy(source)
    End Sub

    Friend ReadOnly Property Input As SpreadsheetRangeData
        Get
            Return _range
        End Get
    End Property

    Public Function CopySource() As SpreadsheetRangeData
        Return SpreadsheetSelectionTransport.Copy(_range)
    End Function
End Class

Friend NotInheritable Class RegressionPredictionDesign
    Private ReadOnly _effects As RegressionEffectModel
    Private ReadOnly _keys As String()
    Private ReadOnly _offset As String
    Private ReadOnly _omitReference As Boolean
    Private ReadOnly _ignoreCase As Boolean
    Private ReadOnly _precisionPowers As Boolean
    Private ReadOnly _requireNumericCells As Boolean
    Private ReadOnly _trainingTerms As Dictionary(Of String, TermSpec)

    Friend Sub New(effects As RegressionEffectModel, keys As IEnumerable(Of String), offset As String,
                   omitReference As Boolean, ignoreCase As Boolean, precisionPowers As Boolean,
                   Optional trainingTerms As Dictionary(Of String, TermSpec) = Nothing,
                   Optional requireNumericCells As Boolean = False)
        _effects = effects
        _keys = keys.ToArray()
        _offset = offset
        _omitReference = omitReference
        _ignoreCase = ignoreCase
        _precisionPowers = precisionPowers
        _requireNumericCells = requireNumericCells
        If trainingTerms IsNot Nothing Then _trainingTerms = trainingTerms.ToDictionary(
            Function(entry) entry.Key, Function(entry) RegressionAuthoredEffect.CopySpec(entry.Value), StringComparer.Ordinal)
    End Sub

    Friend Function ForEffects(effects As RegressionEffectModel) As RegressionPredictionDesign
        Return New RegressionPredictionDesign(effects, _keys, _offset, _omitReference, _ignoreCase, _precisionPowers,
            effects.ToTermSpecs(), _requireNumericCells)
    End Function

    Friend Shared Function Report(code As String, message As String, path As String,
                                 Optional cell As SpreadsheetFrameCell = Nothing) As SpreadsheetValidationReport
        Return New SpreadsheetValidationReport({New SpreadsheetValidationIssue(code, SpreadsheetValidationSeverity.Error, message, path,
            If(cell?.SelectedRow, 0), If(cell?.SelectedColumn, 0), If(cell?.WorksheetRow, 0), If(cell?.WorksheetColumn, 0))})
    End Function

    Friend Shared Function Prepare(model As SpreadsheetModelInput, request As RegressionPredictionRequest,
                                   cancellation As CancellationToken) As RegressionPredictionRows
        If request Is Nothing Then Return Nothing
        If model?.PredictionDesign Is Nothing Then
            Throw New SpreadsheetInputValidationException(Report("regression.prediction.design", "Validate the training design before supplying new observations.", "prediction"))
        End If
        Return model.PredictionDesign.Expand(model, request.Input, cancellation)
    End Function

    Private Function Expand(model As SpreadsheetModelInput, source As SpreadsheetRangeData,
                            cancellation As CancellationToken) As RegressionPredictionRows
        cancellation.ThrowIfCancellationRequested()
        Dim data = RectangularCategoricalParsers.ParseDataFrame(source, New SpreadsheetDataFrameParseOptions With {.Header = SpreadsheetHeaderMode.Required})
        If Not data.Success Then Throw New SpreadsheetInputValidationException(Report("regression.prediction.headers",
            "Give the prediction range a header row and use the exact training column names.", "prediction.headers"))
        Dim frame = data.Data
        Dim roles = model.RequiredPredictorNames.Concat(If(_offset Is Nothing, Array.Empty(Of String)(), {_offset})).ToArray()
        Dim predictors = model.RawPredictorNames
        Dim selected(frame.ColumnCount - 1) As String
        For i As Integer = 0 To selected.Length - 1
            Dim header = source.Rows(0)(i)
            If header Is Nothing OrElse header.Kind <> SpreadsheetCellKind.Text OrElse String.IsNullOrWhiteSpace(header.TextValue) Then
                Throw New SpreadsheetInputValidationException(Report("regression.prediction.headers", "Use nonblank text headers.", "prediction.headers"))
            End If
            selected(i) = header.TextValue.Trim()
        Next
        If selected.Distinct(StringComparer.Ordinal).Count() <> selected.Length Then
            Throw New SpreadsheetInputValidationException(Report("regression.prediction.headers", "Use unique prediction column headers.", "prediction.headers"))
        End If
        If roles.Any(Function(role) Not selected.Contains(role, StringComparer.Ordinal)) Then
            Throw New SpreadsheetInputValidationException(Report("regression.prediction.role", "Include every required predictor and the fitted offset role using their training headers.", "prediction.headers"))
        End If
        Dim factorLevels = model.CategoricalColumns.ToDictionary(Function(factor) factor.ColumnName, StringComparer.Ordinal)
        Dim levels = factorLevels.ToDictionary(Function(item) item.Key,
            Function(item) item.Value.Levels.ToDictionary(Function(level) level.Value.Key, Function(level) level.Code, StringComparer.Ordinal),
            StringComparer.Ordinal)
        ' The accepted effect compiler discovers factors from the matrix. Supply the frozen
        ' training levels in bounded extra rows, then discard those rows before evaluation.
        Dim n = frame.RowCount
        Dim padding = If(levels.Count = 0, 0, levels.Max(Function(item) item.Value.Count))
        If CLng(n + padding) * Math.Max(predictors.Count, model.DesignColumnCount) > 100000L Then
            Throw New SpreadsheetInputValidationException(Report("regression.prediction.design-budget", "Reduce the number of new observations for this expanded design.", "prediction"))
        End If
        Dim raw(n + padding - 1, predictors.Count - 1) As Double
        Dim cellPolicy As New SpreadsheetCellPolicyOptions With {.NumericText = If(_requireNumericCells,
            SpreadsheetNumericTextPolicy.Reject, SpreadsheetNumericTextPolicy.Invariant),
            .MissingText = SpreadsheetMissingTextPolicy.BlankOrWhitespaceText}
        For p As Integer = 0 To predictors.Count - 1
            Dim name = predictors(p)
            If Not model.RequiredPredictorNames.Contains(name, StringComparer.Ordinal) Then Continue For
            Dim col = Array.IndexOf(selected, name)
            Dim codes As Dictionary(Of String, Double) = Nothing
            levels.TryGetValue(name, codes)
            For row As Integer = 0 To n - 1
                cancellation.ThrowIfCancellationRequested()
                Dim cell = frame.Cell(row, col)
                If codes Is Nothing Then
                    raw(row, p) = Numeric(cell, cellPolicy, "prediction.predictors")
                Else
                    Try
                        Dim eval = SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), cellPolicy)
                        If eval.IsMissing OrElse eval.IsError Then Throw New ArgumentException()
                        Dim category As New SpreadsheetCategoryValue(cell.ToCellValue(), _ignoreCase)
                        If codes.TryGetValue(category.Key, raw(row, p)) Then Continue For
                    Catch ex As ArgumentException
                    End Try
                    Throw New SpreadsheetInputValidationException(Report("regression.prediction.level",
                        "Choose a nonmissing predictor level present in the training design.", "prediction.predictors", cell))
                End If
            Next
            If codes Is Nothing Then Continue For
            Dim seed = codes.Values.ToArray()
            For i As Integer = 0 To padding - 1
                raw(n + i, p) = seed(i Mod seed.Length)
            Next
        Next
        Dim offsets As Double() = Nothing
        If _offset IsNot Nothing Then
            Dim column = Array.IndexOf(selected, _offset)
            offsets = Enumerable.Range(0, n).Select(Function(i) Numeric(frame.Cell(i, column), cellPolicy, "prediction.offset")).ToArray()
        End If
        Dim width = model.DesignColumnCount - If(model.IncludesIntercept, 1, 0)
        Dim expanded(n - 1, width - 1) As Double
        Dim powers As New List(Of LinearModelPolynomialColumn)
        If width > 0 Then
            Dim work As Double(,) = Nothing, labels As String() = Nothing
            Try
                Dim terms = If(_trainingTerms Is Nothing, _effects.ToTermSpecs(), _trainingTerms.ToDictionary(
                    Function(entry) entry.Key, Function(entry) RegressionAuthoredEffect.CopySpec(entry.Value), StringComparer.Ordinal))
                RegressionDesignCore.BuildExpandedPredictorMatrix(raw, _keys, _effects.Effects.Select(Function(effect) effect.Key), terms, _omitReference,
                    work, labels, If(_precisionPowers, powers, Nothing))
            Catch ex As ArgumentException
                Throw New SpreadsheetInputValidationException(Report("regression.prediction.design", "Predictor values could not be expanded using the training design.", "prediction.predictors"))
            End Try
            If work Is Nothing OrElse work.GetLength(1) <> width OrElse Not labels.SequenceEqual(
                model.PredictorNames.Skip(If(model.IncludesIntercept, 1, 0)), StringComparer.Ordinal) Then
                Throw New SpreadsheetInputValidationException(Report("regression.prediction.design", "The expanded prediction columns differ from the training parameter order.", "prediction.predictors"))
            End If
            For row As Integer = 0 To n - 1
                For col As Integer = 0 To width - 1
                    expanded(row, col) = work(row, col)
                    If Not RegressionRequestPolicy.Finite(expanded(row, col)) Then
                        Throw New SpreadsheetInputValidationException(Report("regression.prediction.nonfinite", "A transformed predictor exceeds finite precision.", "prediction.predictors", frame.Cell(row, 0)))
                    End If
                Next
            Next
        End If
        Return New RegressionPredictionRows(expanded, powers, offsets, frame)
    End Function

    Private Shared Function Numeric(cell As SpreadsheetFrameCell, policy As SpreadsheetCellPolicyOptions, field As String) As Double
        Try
            Dim result = SpreadsheetCellValuePolicy.Evaluate(cell.ToCellValue(), policy)
            If result.HasNumericValue AndAlso Not result.IsMissing AndAlso Not result.IsError Then Return result.NumericValue
        Catch ex As ArgumentException
        End Try
        Throw New SpreadsheetInputValidationException(Report("regression.prediction.value", "Enter a finite numeric value in every required prediction cell.", field, cell))
    End Function
End Class

Friend NotInheritable Class RegressionPredictionRows
    Friend Sub New(expanded As Double(,), powers As IReadOnlyList(Of LinearModelPolynomialColumn),
                   offsets As Double(), source As SpreadsheetRectangularDataFrameInput)
        Me.Expanded = expanded
        Me.Powers = powers
        Me.Offsets = offsets
        Me.Source = source
    End Sub

    Friend ReadOnly Property Expanded As Double(,)
    Friend ReadOnly Property Powers As IReadOnlyList(Of LinearModelPolynomialColumn)
    Friend ReadOnly Property Offsets As Double()
    Friend ReadOnly Property Source As SpreadsheetRectangularDataFrameInput

    Friend Function Means(beta As Double(), includeIntercept As Boolean, link As Link) As Object(,)
        Dim values(Source.RowCount, 1) As Object
        values(0, 0) = "Predicted response"
        values(0, 1) = "Linear predictor"
        For i As Integer = 0 To Source.RowCount - 1
            Dim eta = UdfNumericPreparation.ComputeLinearPredictor(Expanded, i, beta, includeIntercept, Offsets)
            Dim mean As Double = Double.NaN
            If RegressionRequestPolicy.Finite(eta) Then mean = link.inverse(eta)
            values(i + 1, 0) = mean
            values(i + 1, 1) = eta
        Next
        Return values
    End Function

    Friend Function Linear(fit As LinearModel) As Object(,)
        Dim prediction = fit.PredictExpanded(Expanded, Powers)
        Dim values(Source.RowCount, 0) As Object
        values(0, 0) = "Predicted response"
        For i As Integer = 0 To Source.RowCount - 1 : values(i + 1, 0) = prediction(i) : Next
        Return values
    End Function

    Friend Function Categorical(input As PreparedCategoricalLogitInput, coefficients As Double()) As Object(,)
        Dim nominal = input.Options.Kind = CategoricalLogitKind.Multinomial
        Dim baseline = input.Baseline
        Dim levels = If(nominal, input.Levels.Where(Function(level) level.Code <> baseline.Code).Concat({baseline}).ToArray(),
                        input.Levels.ToArray())
        Dim axes = levels.Select(Function(level) level.Code).ToArray()
        Dim width = Expanded.GetLength(1)
        Dim calculation = If(nominal,
            UdfExtendedModelReports.BuildMultinomialPrediction(Expanded, coefficients, axes, Offsets, Source.RowCount,
                True, width + If(input.Model.IncludesIntercept, 1, 0), input.Model.IncludesIntercept, axes.Last(), axes.Length),
            UdfExtendedModelReports.BuildOrdinalPrediction(Expanded, coefficients, axes, Offsets, Source.RowCount,
                True, width, Nothing))
        Dim values = TryCast(calculation, Object(,))
        If values Is Nothing Then Return Nothing
        values(0, 0) = "Predicted category"
        Dim probabilities = If(nominal, axes.Length, 2)
        If nominal Then
            For i As Integer = 0 To levels.Length - 2
                values(0, i + 1) = "Linear predictor | " & levels(i).Label & " versus " & baseline.Label
            Next
        End If
        For i As Integer = 0 To levels.Length - 1
            values(0, probabilities + i) = RegressionDiagnosticOutput.ProbabilityPrefix & levels(i).Label
        Next
        Dim labels = levels.ToDictionary(Function(level) level.Code, Function(level) level.Label)
        For i As Integer = 1 To Source.RowCount : values(i, 0) = labels(CInt(values(i, 0))) : Next
        Return values
    End Function

    Friend Sub Append(tables As List(Of OutputTableArtifact), warnings As List(Of AnalysisWarning), values As Object(,),
                      ByRef hold As String)
        If hold IsNot Nothing Then Return
        If values Is Nothing OrElse values.GetLength(0) <> Source.RowCount + 1 Then
            warnings.Add(New AnalysisWarning("regression.prediction.unavailable", "Fitted estimates are unavailable for the selected prediction observations.", "prediction"))
            Return
        End If
        Dim count = values.GetLength(1)
        If CLng(Source.RowCount + 1) * (count + 3) + tables.Sum(Function(t) CLng(t.RowCount) * t.ColumnCount) > 10000L Then
            hold = "The complete report with new predictions exceeds the worksheet output budget."
            warnings.Add(New AnalysisWarning("regression.prediction.write-budget", hold, "prediction"))
            Return
        End If
        Dim output(Source.RowCount, count + 2) As Object
        output(0, 0) = "Prediction worksheet"
        output(0, 1) = "Worksheet row"
        output(0, 2) = "Selected row"
        Dim missing As Integer
        For i As Integer = 0 To Source.RowCount
            If i > 0 Then
                Dim cell = Source.Cell(i - 1, 0)
                output(i, 0) = Source.WorksheetName
                output(i, 1) = If(cell.WorksheetRow > 0, cell.WorksheetRow, cell.SelectedRow)
                output(i, 2) = cell.SelectedRow
            End If
            For j As Integer = 0 To count - 1
                Dim value = values(i, j)
                If TypeOf value Is Double AndAlso Not RegressionRequestPolicy.Finite(CDbl(value)) Then
                    missing += 1
                Else
                    output(i, j + 3) = value
                End If
            Next
        Next
        If missing > 0 Then warnings.Add(New AnalysisWarning("regression.prediction.fields-unavailable",
            missing.ToString(CultureInfo.InvariantCulture) & " prediction value(s) are blank because the fitted model cannot represent them.", "prediction"))
        tables.Add(New OutputTableArtifact("table-regression-new-predictions", New ResultTableOutputModel(output, headerTopRows:=1, headerLeftColumns:=1),
            "Predictions for new observations"))
    End Sub
End Class
