Option Explicit On
Option Strict On
Option Infer On
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Core.WorksheetCompatibility
Imports BESHStatNG.Core.assumptions
Imports BESHStatNG.Core.parametric
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Core.survival

Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.SampleSizeCalc
Imports BESHStatNG.Core.WorksheetCompatibility.UdfNumericPreparation
Imports BESHStatNG.Excel.Common.UdfOutputTablesReports
Imports BESHStatNG.Excel.Common.UdfRegressionOutputReports


    Public NotInheritable Class PlotDataUDFsReports
        Private Sub New()
        End Sub

        Public Shared Function BuildCalibrationPointsTable(rows As IList(Of Global.BESHStatNG.Core.regression.CalibrationBinSummary), missingIntervalValue As Double) As UdfReportProjection
            Dim out(rows.Count, 7) As Object
            out(0, 0) = "Bin"
            out(0, 1) = "N"
            out(0, 2) = "MeanPredicted"
            out(0, 3) = "ObservedRate"
            out(0, 4) = "LowerCI"
            out(0, 5) = "UpperCI"
            out(0, 6) = "ErrorMinus"
            out(0, 7) = "ErrorPlus"

            For i As Integer = 0 To rows.Count - 1
                Dim r = rows(i)
                out(i + 1, 0) = r.BinIndex
                out(i + 1, 1) = r.N
                out(i + 1, 2) = r.MeanPredicted
                out(i + 1, 3) = r.ObservedRate
                out(i + 1, 4) = r.LowerCI
                out(i + 1, 5) = r.UpperCI
                out(i + 1, 6) = If(Double.IsNaN(r.LowerCI), missingIntervalValue, r.ObservedRate - r.LowerCI)
                out(i + 1, 7) = If(Double.IsNaN(r.UpperCI), missingIntervalValue, r.UpperCI - r.ObservedRate)
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildRocPointsTable(cutoffTable As Object(,), isLowerDirection As Boolean, tryFinite As UdfModelProfilePreparation.FiniteDoubleReader) As Object(,)
            If cutoffTable Is Nothing OrElse cutoffTable.GetLength(0) < 2 Then
                Return UdfOutputTablesReports.BuildSimpleNoteTable("ROC", "No ROC cut-off table was returned.").ToOutputModel().Values
            End If

            Dim n As Integer = cutoffTable.GetLength(0) - 1
            Dim out(n + 2, 4) As Object
            out(0, 0) = "Threshold"
            out(0, 1) = "Sensitivity"
            out(0, 2) = "Specificity"
            out(0, 3) = "FalsePositiveRate"
            out(0, 4) = "TruePositiveRate"

            out(1, 0) = ""
            out(1, 1) = 1.0R
            out(1, 2) = 0.0R
            out(1, 3) = 1.0R
            out(1, 4) = 1.0R

            For i As Integer = 1 To n
                Dim thresholdObj As Object = cutoffTable(i, 0)
                Dim threshold As Double
                If tryFinite(thresholdObj, threshold) Then
                    out(i + 1, 0) = If(isLowerDirection, -threshold, threshold)
                Else
                    out(i + 1, 0) = thresholdObj
                End If

                Dim sens As Double = Convert.ToDouble(cutoffTable(i, 1), CultureInfo.InvariantCulture)
                Dim spec As Double = Convert.ToDouble(cutoffTable(i, 2), CultureInfo.InvariantCulture)
                out(i + 1, 1) = sens
                out(i + 1, 2) = spec
                out(i + 1, 3) = 1.0R - spec
                out(i + 1, 4) = sens
            Next

            out(n + 2, 0) = ""
            out(n + 2, 1) = 0.0R
            out(n + 2, 2) = 1.0R
            out(n + 2, 3) = 0.0R
            out(n + 2, 4) = 0.0R
            Return out
        End Function

        Public Shared Function BuildRocStatsTable(summaryTable As Object(,)) As Object(,)
            If summaryTable Is Nothing OrElse summaryTable.GetLength(0) < 2 Then
                Return UdfOutputTablesReports.BuildSimpleNoteTable("ROC", "No ROC summary table was returned.").ToOutputModel().Values
            End If

            Dim bodyRows As Integer = summaryTable.GetLength(0) - 1
            Dim out(bodyRows, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            For i As Integer = 1 To bodyRows
                out(i, 0) = summaryTable(i, 0)
                out(i, 1) = summaryTable(i, 1)
            Next
            Return out
        End Function
        Public Shared Function BuildHistogramPartsPrepared(groups()() As Double, names() As String, resolvedRule As String, computeBins As Func(Of Double(), String, Object(,))) As List(Of Object(,))
            Dim parts As New List(Of Object(,))()

            For i As Integer = 0 To groups.Length - 1
                Dim values() As Double = groups(i)
                If values Is Nothing OrElse values.Length < 1 Then Continue For

                Dim bins As Object(,) = computeBins(values, resolvedRule)
                If bins Is Nothing OrElse bins.GetLength(0) < 1 Then Continue For

                Dim part(bins.GetLength(0), 2) As Object
                part(0, 0) = "Group"
                part(0, 1) = "BinMidpoint"
                part(0, 2) = "Frequency"
                For r As Integer = 0 To bins.GetLength(0) - 1
                    part(r + 1, 0) = names(i)
                    part(r + 1, 1) = bins(r, 0)
                    part(r + 1, 2) = bins(r, 1)
                Next
                parts.Add(part)
            Next

            Return parts
        End Function

        Public Shared Function BuildHistogramNormalPartsPrepared(groups()() As Double, names() As String, resolvedRule As String, computeBins As Func(Of Double(), String, Object(,)), computeOverlay As Func(Of Double(), Double(), Double(,))) As List(Of Object(,))
            Dim parts As New List(Of Object(,))()

            For i As Integer = 0 To groups.Length - 1
                Dim values() As Double = groups(i)
                If values Is Nothing OrElse values.Length < 2 Then Continue For

                Dim bins As Object(,) = computeBins(values, resolvedRule)
                If bins Is Nothing OrElse bins.GetLength(0) < 1 Then Continue For

                Dim mids(bins.GetLength(0) - 1) As Double
                For r As Integer = 0 To bins.GetLength(0) - 1
                    mids(r) = Convert.ToDouble(bins(r, 0), CultureInfo.InvariantCulture)
                Next

                Dim overlay As Double(,) = computeOverlay(values, mids)
                If overlay Is Nothing OrElse overlay.GetLength(0) < 1 Then Continue For

                Dim part(overlay.GetLength(0), 2) As Object
                part(0, 0) = "Group"
                part(0, 1) = "X"
                part(0, 2) = "NormalFrequency"
                For r As Integer = 0 To overlay.GetLength(0) - 1
                    part(r + 1, 0) = names(i)
                    part(r + 1, 1) = overlay(r, 0)
                    part(r + 1, 2) = overlay(r, 1)
                Next
                parts.Add(part)
            Next

            Return parts
        End Function

        ''' <summary>Additive bin-mode path. The existing delegate contract and successful
        ''' pretty results remain unchanged; raw spill cells use the stored partition.</summary>
        Public Shared Function BuildHistogramPartsPrepared(groups()() As Double, names() As String, resolvedRule As String, prettyBreaks As Boolean) As List(Of Object(,))
            If prettyBreaks Then Return BuildHistogramPartsPrepared(groups, names, resolvedRule, AddressOf HistogramBinningCore.HistogramBinsComputation)
            Dim parts As New List(Of Object(,)), rows As Long = 1
            For i = 0 To groups.Length - 1
                Dim values = groups(i)
                If values Is Nothing OrElse values.Length = 0 Then Continue For
                Dim bins = HistogramBinningCore.ComputeWithEdges(values, resolvedRule, False).Bins
                rows += bins.GetLength(0)
                If rows > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New InvalidOperationException("Raw histogram data exceed the worksheet spill row limit.")
                Dim part(bins.GetLength(0), 2) As Object
                part(0, 0) = "Group" : part(0, 1) = "BinMidpoint" : part(0, 2) = "Frequency"
                For row = 0 To bins.GetLength(0) - 1
                    part(row + 1, 0) = names(i) : part(row + 1, 1) = bins(row, 0) : part(row + 1, 2) = bins(row, 1)
                Next
                parts.Add(part)
            Next
            Return parts
        End Function

        ''' <summary>Raw normal coordinates use the authoritative nominal width, including
        ''' one bin. Undefined optional fits propagate to the established UDF error policy.</summary>
        Public Shared Function BuildHistogramNormalPartsPrepared(groups()() As Double, names() As String, resolvedRule As String, prettyBreaks As Boolean) As List(Of Object(,))
            If prettyBreaks Then Return BuildHistogramNormalPartsPrepared(groups, names, resolvedRule, AddressOf HistogramBinningCore.HistogramBinsComputation, AddressOf HistogramBinningCore.GaussOverlayComputation)
            Dim parts As New List(Of Object(,)), rows As Long = 1
            For i = 0 To groups.Length - 1
                Dim values = groups(i)
                If values Is Nothing OrElse values.Length < 2 Then Continue For
                Dim partition = HistogramBinningCore.ComputeWithEdges(values, resolvedRule, False)
                Dim overlay = HistogramBinningCore.GaussOverlayComputation(DirectCast(values.Clone(), Double()), partition.BinWidth)
                rows += overlay.GetLength(0)
                If rows > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New InvalidOperationException("Raw normal-overlay data exceed the worksheet spill row limit.")
                Dim part(overlay.GetLength(0), 2) As Object
                part(0, 0) = "Group" : part(0, 1) = "X" : part(0, 2) = "NormalFrequency"
                For row = 0 To overlay.GetLength(0) - 1
                    part(row + 1, 0) = names(i) : part(row + 1, 1) = overlay(row, 0) : part(row + 1, 2) = overlay(row, 1)
                Next
                parts.Add(part)
            Next
            Return parts
        End Function

        Public Shared Function BuildKaplanMeierStepTablePrepared(rawCurves As Object(), countRecord As Func(Of Object, Global.BESHStatNG.Core.survival.SurvivalTableRecord), fillRecord As Func(Of Object, Global.BESHStatNG.Core.survival.SurvivalTableRecord), noteTable As Func(Of String, String, Object(,))) As Object(,)
            Dim totalRows As Integer = 1 'header

            For Each groupObj As Object In rawCurves
                If groupObj Is Nothing Then Continue For
                Dim items As IEnumerable = TryCast(groupObj, IEnumerable)
                If items Is Nothing Then Continue For
                Dim recs As List(Of Global.BESHStatNG.Core.survival.SurvivalTableRecord) = items.Cast(Of Object)().Select(countRecord).ToList()
                If recs.Count = 0 Then Continue For
                totalRows += 1 + 2 * recs.Count
            Next

            If totalRows <= 1 Then
                Return noteTable("Kaplan-Meier", "No survival-curve rows were returned.")
            End If

            Dim out(totalRows - 1, 6) As Object
            out(0, 0) = "Group"
            out(0, 1) = "PlotOrder"
            out(0, 2) = "Time"
            out(0, 3) = "Survival"
            out(0, 4) = "LowerCI"
            out(0, 5) = "UpperCI"
            out(0, 6) = "AtRisk"

            Dim row As Integer = 1
            For Each groupObj As Object In rawCurves
                If groupObj Is Nothing Then Continue For
                Dim items As IEnumerable = TryCast(groupObj, IEnumerable)
                If items Is Nothing Then Continue For
                Dim recs As List(Of Global.BESHStatNG.Core.survival.SurvivalTableRecord) = items.Cast(Of Object)().Select(fillRecord).ToList()
                If recs.Count = 0 Then Continue For

                Dim groupName As String = recs(0).strGroup
                Dim prevProb As Double = 1.0R
                Dim prevLL As Double = 1.0R
                Dim prevUL As Double = 1.0R
                Dim plotOrder As Integer = 1

                out(row, 0) = groupName
                out(row, 1) = plotOrder
                out(row, 2) = 0.0R
                out(row, 3) = 1.0R
                out(row, 4) = 1.0R
                out(row, 5) = 1.0R
                out(row, 6) = recs(0).AtRisk
                row += 1
                plotOrder += 1

                For Each rec As Global.BESHStatNG.Core.survival.SurvivalTableRecord In recs
                    out(row, 0) = groupName
                    out(row, 1) = plotOrder
                    out(row, 2) = rec.Time
                    out(row, 3) = prevProb
                    out(row, 4) = prevLL
                    out(row, 5) = prevUL
                    out(row, 6) = ""
                    row += 1
                    plotOrder += 1

                    out(row, 0) = groupName
                    out(row, 1) = plotOrder
                    out(row, 2) = rec.Time
                    out(row, 3) = rec.Prob
                    out(row, 4) = rec.ProbCILL
                    out(row, 5) = rec.ProbCIUL
                    out(row, 6) = rec.AtRisk
                    row += 1
                    plotOrder += 1

                    prevProb = rec.Prob
                    prevLL = rec.ProbCILL
                    prevUL = rec.ProbCIUL
                Next
            Next

            Return out
        End Function

        Public Shared Function StackHomogeneousTablesPrepared(tables As List(Of Object(,))) As Object(,)
            Dim cols As Integer = tables(0).GetLength(1)
            Dim totalRows As Integer = 1
            For Each tbl As Object(,) In tables
                totalRows += Math.Max(0, tbl.GetLength(0) - 1)
            Next

            Dim out(totalRows - 1, cols - 1) As Object
            For j As Integer = 0 To cols - 1
                out(0, j) = tables(0)(0, j)
            Next

            Dim row As Integer = 1
            For Each tbl As Object(,) In tables
                For i As Integer = 1 To tbl.GetLength(0) - 1
                    For j As Integer = 0 To cols - 1
                        out(row, j) = tbl(i, j)
                    Next
                    row += 1
                Next
            Next

            Return out
        End Function

    End Class

    Public NotInheritable Class AssumptionsUDFsReports
        Private Sub New()
        End Sub

        Private Shared Function IsFinite(value As Double) As Boolean
            Return Not Double.IsNaN(value) AndAlso Not Double.IsInfinity(value)
        End Function

        Public Shared Function PrepareShapiroWilk(x() As Double) As UdfReportProjection
            Dim errText As String = String.Empty
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.ShapiroWilk(x, errText)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable("Shapiro-Wilk Test", "W statistic", res.TestStatistics1, "Two-sided p-value", res.Pvalue)
        End Function

        Public Shared Function PrepareDAgostino(x() As Double) As UdfReportProjection
            Dim errText As String = String.Empty
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.DAgostino(x, errText)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable("D'Agostino-Pearson K² Test", "K² statistic", res.TestStatistics1, "Two-sided p-value", res.Pvalue)
        End Function

        Public Shared Function PrepareAndersonDarling(x() As Double) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.AndersonDarlingTEST(x)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) Then Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            Dim label = "Approximate upper-tail p-value"
            Dim available = IsFinite(res.Pvalue) AndAlso res.Pvalue >= 0.0R AndAlso res.Pvalue <= 1.0R
            If available AndAlso Not String.IsNullOrWhiteSpace(res.strSpecialInformation) Then label &= " (" & res.strSpecialInformation & ")"
            Dim projection = UdfSpillPreparation.TwoValueTable("Anderson-Darling Test", "Adjusted AD statistic", res.TestStatistics1, label, res.Pvalue)
            Dim model = projection.ToOutputModel()
            If Not available Then
                model.Values(2, 1) = If(String.IsNullOrWhiteSpace(res.strSpecialInformation),
                    "Unavailable: fitted-normal AD approximation numerical domain.", res.strSpecialInformation)
            End If
            'Every cell in this fixed three-by-two table is already assigned. Raw
            'keeps this AD-only probability numeric through the actual materializer;
            'other UDF display preparations and the p-cell metadata are unchanged.
            Return New UdfReportProjection(model, UdfReportPreparation.Raw)
        End Function

        Public Shared Function PrepareFlignerKilleen(data()() As Double) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.FlignerKilleenTEST(data)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable("Fligner-Killeen Test", "Chi-square statistic", res.TestStatistics1, "Two-sided p-value", res.Pvalue)
        End Function

        Public Shared Function PrepareLevene(data()() As Double, useMedian As Boolean, label As String) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.LeveneTEST(data, useMedian)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable(label, "F statistic", res.TestStatistics1, "P-value", res.Pvalue)
        End Function

        Public Shared Function PrepareBartlett(data()() As Double) As UdfReportProjection
            For Each g In data
                If g Is Nothing OrElse g.Length < 2 Then Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            Next

            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.BartlettTEST(data)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Dim table As New ResultTable()
            table.SetBody(New Object(,) {{"K-squared", res.TestStatistics1}, {"df", res.DF1}, {"P-value", res.Pvalue}})
            table.AddPvalueCellToFormat(3, 2)
            table.AddHeaderTopRow({"Bartlett Test", ""})
            Return New UdfReportProjection(table.ToOutputModel(), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function PrepareSquaredRanks(data()() As Double) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.SquaredRanksTestVARIANCE(data)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable("Squared Ranks Test", "Chi-square statistic", res.TestStatistics1, "P-value", res.Pvalue)
        End Function

        Public Shared Function PrepareMauchly(mat(,) As Double) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.MauchlyTest(mat)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            If mat.GetLength(1) > 3 Then
                Return UdfSpillPreparation.TwoValueTable("Mauchly Sphericity (R 4.5.1 second-order approximation)", "Approximate chi-square statistic", res.TestStatistics1, "Approximate p-value", res.Pvalue)
            End If
            Return UdfSpillPreparation.TwoValueTable("Mauchly's Test of Sphericity", "Chi-square statistic", res.TestStatistics1, "P-value", res.Pvalue)
        End Function

        Public Shared Function PrepareSymmetry(x() As Double, methodInternal As String, title As String) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.SymmetryTest(x, methodInternal)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.Pvalue) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return UdfSpillPreparation.TwoValueTable(title, "Test statistic", res.TestStatistics1, "Two-sided p-value", res.Pvalue)
        End Function

        Public Shared Function PrepareGrubbs(x() As Double, alphaValue As Double) As UdfReportProjection
            Dim res As TestResult = Global.BESHStatNG.Core.assumptions.Grubbs(x, alphaValue)
            If res Is Nothing OrElse Not IsFinite(res.TestStatistics1) OrElse Not IsFinite(res.TestStatistics2) Then
                Return UdfReportProjection.FromFault(UdfReportFault.InvalidNumber)
            End If

            Return BuildGrubbsTable(alphaValue, res)
        End Function


        Public Shared Function BuildGrubbsTable(alpha As Double, res As TestResult) As UdfReportProjection
            Dim t As New ResultTable
            t.SetBody(New Object(,) {
                {"Alpha", alpha},
                {"Critical statistic", res.TestStatistics1},
                {"Observed statistic", res.TestStatistics2},
                {"Result", If(String.IsNullOrWhiteSpace(res.strSpecialInformation), "", res.strSpecialInformation)}
            })
            t.AddHeaderTopRow({"Grubbs Test", ""})
            Return New UdfReportProjection(t.ToOutputModel(), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildRosnerTable(alpha As Double, outliers() As Double, addCaution As Boolean) As UdfReportProjection
            Dim nOut As Integer = If(outliers Is Nothing, 0, outliers.Length)
            Dim rows As Integer = 3 + Math.Max(1, nOut)
            Dim body(rows - 1, 1) As Object
            body(0, 0) = "Alpha"
            body(0, 1) = alpha
            body(1, 0) = "Number of outliers"
            body(1, 1) = nOut
            body(2, 0) = "List of outliers"
            If nOut > 0 Then
                body(2, 1) = outliers(0)
            Else
                body(2, 1) = ""
            End If
            For i As Integer = 1 To nOut - 1
                body(2 + i, 0) = ""
                body(2 + i, 1) = outliers(i)
            Next
            If nOut = 0 Then
                body(3, 0) = ""
                body(3, 1) = ""
            End If

            Dim t As New ResultTable
            t.SetBody(body)
            t.AddHeaderTopRow({"Rosner Generalized ESD Test", ""})
            If addCaution Then
                t.AddFootnote("Interpret with caution for sample sizes below 25.")
            End If
            Return New UdfReportProjection(t.ToOutputModel(), UdfReportPreparation.NormalizeBlanks)
        End Function
    End Class
    Public NotInheritable Class MultivariateAnalysisUDFsReports
        Private Sub New()
        End Sub

        Public Shared Function BuildClusterPreprocessingTable(varNames() As String, locations() As Double, scales() As Double,
                                                        mode As Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode) As UdfReportProjection
            Dim varCount As Integer = 0
            If varNames IsNot Nothing Then
                varCount = varNames.Length
            ElseIf locations IsNot Nothing Then
                varCount = locations.Length
            ElseIf scales IsNot Nothing Then
                varCount = scales.Length
            End If

            If mode = Global.BESHStatNG.Core.Multivariate.ClusterStandardizationMode.None OrElse varCount <= 0 Then
                Dim note(1, 1) As Object
                note(0, 0) = "Setting"
                note(0, 1) = "Value"
                note(1, 0) = "Standardization"
                note(1, 1) = "None"
                Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(note), UdfReportPreparation.Raw)
            End If

            Dim out(varCount, 2) As Object
            out(0, 0) = "Variable"
            out(0, 1) = "Location"
            out(0, 2) = "Scale"
            For i As Integer = 0 To varCount - 1
                out(i + 1, 0) = If(varNames IsNot Nothing AndAlso i < varNames.Length, CType(varNames(i), Object), CType("X" & (i + 1).ToString(CultureInfo.InvariantCulture), Object))
                out(i + 1, 1) = If(locations IsNot Nothing AndAlso i < locations.Length, CType(locations(i), Object), CType(Nothing, Object))
                out(i + 1, 2) = If(scales IsNot Nothing AndAlso i < scales.Length, CType(scales(i), Object), CType(Nothing, Object))
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function BuildRemovedRowsOutput(rowIds() As Integer, rowLabels() As String) As UdfReportProjection
            If rowIds Is Nothing OrElse rowIds.Length = 0 Then
                Dim note(1, 1) As Object
                note(0, 0) = "Setting"
                note(0, 1) = "Value"
                note(1, 0) = "Removed rows"
                note(1, 1) = "None"
                Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(note), UdfReportPreparation.Raw)
            End If

            Dim hasLabels As Boolean = (rowLabels IsNot Nothing AndAlso rowLabels.Length = rowIds.Length)
            Dim out(rowIds.Length, If(hasLabels, 2, 1)) As Object
            out(0, 0) = "OriginalRow"
            If hasLabels Then
                out(0, 1) = "RowLabel"
                out(0, 2) = "Reason"
            Else
                out(0, 1) = "Reason"
            End If

            For i As Integer = 0 To rowIds.Length - 1
                out(i + 1, 0) = rowIds(i)
                If hasLabels Then
                    out(i + 1, 1) = rowLabels(i)
                    out(i + 1, 2) = "Removed before fitting because at least one analysis variable was missing or non-finite."
                Else
                    out(i + 1, 1) = "Removed before fitting because at least one analysis variable was missing or non-finite."
                End If
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function BuildHierarchicalLeafOrderTable(result As Global.BESHStatNG.Core.Multivariate.HierarchicalClusterResult) As UdfReportProjection
            If result Is Nothing Then Return Nothing

            Dim n As Integer = If(result.ActiveRowIndices Is Nothing, 0, result.ActiveRowIndices.Length)
            Dim out(Math.Max(n, 1), 2) As Object
            out(0, 0) = "DisplayOrder"
            out(0, 1) = "OriginalRow"
            out(0, 2) = "RowLabel"
            If n = 0 Then
                out(1, 0) = 1
                out(1, 1) = Nothing
                out(1, 2) = Nothing
                Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
            End If

            Dim labelByRow As New Dictionary(Of Integer, String)
            If result.ActiveRowLabels IsNot Nothing AndAlso result.ActiveRowLabels.Length = n Then
                For i As Integer = 0 To n - 1
                    labelByRow(result.ActiveRowIndices(i)) = result.ActiveRowLabels(i)
                Next
            End If

            Dim displayOrder() As Integer = If(result.LeafOrder IsNot Nothing AndAlso result.LeafOrder.Length = n,
                                               result.LeafOrder,
                                               result.ActiveRowIndices)
            For i As Integer = 0 To n - 1
                Dim rowId As Integer = displayOrder(i)
                out(i + 1, 0) = i + 1
                out(i + 1, 1) = rowId
                out(i + 1, 2) = If(labelByRow.ContainsKey(rowId), CType(labelByRow(rowId), Object), CType("Obs " & rowId.ToString(CultureInfo.InvariantCulture), Object))
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function BuildCaEigenOutput(model As Global.BESHStatNG.Core.Multivariate.CA, includeHeader As Boolean) As UdfReportProjection
            If model Is Nothing OrElse model.Eigenvalues Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)
            Dim eigen() As Double = model.Eigenvalues
            Dim pct(,) As Double = model.Percents
            Dim out(eigen.Length - 1 + If(includeHeader, 1, 0), 3) As Object
            Dim r0 As Integer = 0
            If includeHeader Then
                out(0, 0) = "Axis"
                out(0, 1) = "Inertia"
                out(0, 2) = "% Inertia"
                out(0, 3) = "Cumulative % Inertia"
                r0 = 1
            End If

            For i As Integer = 0 To eigen.Length - 1
                out(r0 + i, 0) = "Dim " & (i + 1).ToString(CultureInfo.InvariantCulture)
                out(r0 + i, 1) = eigen(i)
                out(r0 + i, 2) = pct(i, 0)
                out(r0 + i, 3) = pct(i, 1)
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildCaOverviewOutput(idHeader As String,
                                               names() As String,
                                               quality() As Double,
                                               mass() As Double,
                                               distance() As Double,
                                               inertia() As Double,
                                               includeHeader As Boolean) As UdfReportProjection
            Dim n As Integer = names.Length
            Dim out(n - 1 + If(includeHeader, 1, 0), 4) As Object
            Dim r0 As Integer = 0
            If includeHeader Then
                out(0, 0) = idHeader
                out(0, 1) = "Quality"
                out(0, 2) = "Mass"
                out(0, 3) = "Distance"
                out(0, 4) = "Inertia"
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = names(i)
                out(r0 + i, 1) = quality(i)
                out(r0 + i, 2) = mass(i)
                out(r0 + i, 3) = distance(i)
                out(r0 + i, 4) = inertia(i)
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function ResolveAvailableAxisCount(preferredAxisCount As Integer, valueSelector As Func(Of Integer, Double())) As Integer
            If preferredAxisCount < 1 OrElse valueSelector Is Nothing Then Return 0
            Dim available As Integer = 0
            For axisIdx As Integer = 0 To preferredAxisCount - 1
                Try
                    Dim values() As Double = valueSelector(axisIdx)
                    If values Is Nothing Then Exit For
                    available += 1
                Catch ex As Exception
                    Exit For
                End Try
            Next
            Return available
        End Function

        Public Shared Function BuildCaAxisMetricOutput(idHeader As String, names() As String, axisPrefix As String,
                                                 axisCount As Integer, valueSelector As Func(Of Integer, Double()),
                                                 includeHeader As Boolean) As UdfReportProjection
            Dim effectiveAxisCount As Integer = ResolveAvailableAxisCount(axisCount, valueSelector)
            If effectiveAxisCount < 1 Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = names.Length
            Dim out(n - 1 + If(includeHeader, 1, 0), effectiveAxisCount) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                out(0, 0) = idHeader
                For j As Integer = 0 To effectiveAxisCount - 1
                    out(0, j + 1) = axisPrefix & (j + 1).ToString(CultureInfo.InvariantCulture)
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = names(i)
            Next

            For j As Integer = 0 To effectiveAxisCount - 1
                Dim values() As Double = valueSelector(j)
                For i As Integer = 0 To n - 1
                    out(r0 + i, j + 1) = values(i)
                Next
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildMcaCategoryOverviewOutput(varNames() As String,
                                                        categories() As String,
                                                        quality() As Double,
                                                        mass() As Double,
                                                        distance() As Double,
                                                        inertia() As Double,
                                                        includeHeader As Boolean) As UdfReportProjection
            Dim n As Integer = categories.Length
            Dim out(n - 1 + If(includeHeader, 1, 0), 5) As Object
            Dim r0 As Integer = 0
            If includeHeader Then
                out(0, 0) = "Variable"
                out(0, 1) = "Category"
                out(0, 2) = "Quality"
                out(0, 3) = "Mass"
                out(0, 4) = "Distance"
                out(0, 5) = "Inertia"
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = varNames(i)
                out(r0 + i, 1) = categories(i)
                out(r0 + i, 2) = quality(i)
                out(r0 + i, 3) = mass(i)
                out(r0 + i, 4) = distance(i)
                out(r0 + i, 5) = inertia(i)
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildMcaCategoryAxisMetricOutput(varNames() As String, categories() As String, axisPrefix As String, axisCount As Integer,
                                                          valueSelector As Func(Of Integer, Double()), includeHeader As Boolean) As UdfReportProjection
            Dim effectiveAxisCount As Integer = ResolveAvailableAxisCount(axisCount, valueSelector)
            If effectiveAxisCount < 1 Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = categories.Length
            Dim out(n - 1 + If(includeHeader, 1, 0), effectiveAxisCount + 1) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                out(0, 0) = "Variable"
                out(0, 1) = "Category"
                For j As Integer = 0 To effectiveAxisCount - 1
                    out(0, j + 2) = axisPrefix & (j + 1).ToString(CultureInfo.InvariantCulture)
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = varNames(i)
                out(r0 + i, 1) = categories(i)
            Next

            For j As Integer = 0 To effectiveAxisCount - 1
                Dim values() As Double = valueSelector(j)
                For i As Integer = 0 To n - 1
                    out(r0 + i, j + 2) = values(i)
                Next
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function CombinedCategoryHeaders(varNames() As String, categories() As String) As String()
            Dim n As Integer = Math.Min(varNames.Length, categories.Length)
            Dim out(n - 1) As String
            For i As Integer = 0 To n - 1
                out(i) = varNames(i) & ": " & categories(i)
            Next
            Return out
        End Function

        Public Shared Function BuildMcaBurtOutput(model As Global.BESHStatNG.Core.Multivariate.CA, includeHeader As Boolean) As UdfReportProjection
            If model Is Nothing OrElse model.BurtTable Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)
            Dim headers() As String = CombinedCategoryHeaders(model.BurtVarNames, model.rowNames)
            Dim n As Integer = model.BurtTable.GetLength(0)
            Dim out(n - 1 + If(includeHeader, 1, 0), n + 1) As Object
            Dim r0 As Integer = 0
            If includeHeader Then
                out(0, 0) = "Variable"
                out(0, 1) = "Category"
                For j As Integer = 0 To n - 1
                    out(0, j + 2) = headers(j)
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = model.BurtVarNames(i)
                out(r0 + i, 1) = model.rowNames(i)
                For j As Integer = 0 To n - 1
                    out(r0 + i, j + 2) = model.BurtTable(i, j)
                Next
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildMcaIndicatorOutput(model As Global.BESHStatNG.Core.Multivariate.CA, includeHeader As Boolean) As UdfReportProjection
            If model Is Nothing OrElse model.DesignMatrix Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)
            Dim headers() As String = CombinedCategoryHeaders(model.BurtVarNames, model.rowNames)
            Dim n As Integer = model.DesignMatrix.GetLength(0)
            Dim p As Integer = model.DesignMatrix.GetLength(1)
            Dim out(n - 1 + If(includeHeader, 1, 0), p) As Object
            Dim r0 As Integer = 0
            If includeHeader Then
                out(0, 0) = "Case"
                For j As Integer = 0 To p - 1
                    out(0, j + 1) = headers(j)
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = i + 1
                For j As Integer = 0 To p - 1
                    out(r0 + i, j + 1) = model.DesignMatrix(i, j)
                Next
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildDiscriminantGroupSummaryTable(model As Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis) As UdfReportProjection
            If model Is Nothing OrElse model.GroupStatistics Is Nothing Then Return Nothing
            Dim n As Integer = model.GroupStatistics.Count
            Dim out(n, 5) As Object
            out(0, 0) = "Group"
            out(0, 1) = "Count"
            out(0, 2) = "Prior"
            out(0, 3) = "Prior %"
            out(0, 4) = "LogDet (Working)"
            out(0, 5) = "Ridge Used"
            For i As Integer = 0 To n - 1
                Dim g = model.GroupStatistics(i)
                out(i + 1, 0) = g.GroupLabel
                out(i + 1, 1) = g.Count
                out(i + 1, 2) = g.PriorProbability
                out(i + 1, 3) = g.PriorProbability * 100.0R
                out(i + 1, 4) = g.LogDeterminantWorking
                out(i + 1, 5) = g.RegularizationUsed
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function BuildDiscriminantMeansTable(model As Global.BESHStatNG.Core.Multivariate.DiscriminantAnalysis,
                                                     useOriginalScale As Boolean) As UdfReportProjection
            If model Is Nothing OrElse model.GroupStatistics Is Nothing Then Return Nothing
            Dim g As Integer = model.GroupStatistics.Count
            If g < 1 Then Return Nothing
            Dim p As Integer = model.GroupStatistics(0).MeanOriginal.Length
            Dim out(g, p) As Object
            out(0, 0) = "Group"
            For j As Integer = 0 To p - 1
                out(0, j + 1) = model.PreparedData.VariableNames(j)
            Next
            For i As Integer = 0 To g - 1
                out(i + 1, 0) = model.GroupStatistics(i).GroupLabel
                Dim values() As Double = If(useOriginalScale, model.GroupStatistics(i).MeanOriginal, model.GroupStatistics(i).MeanWorking)
                For j As Integer = 0 To p - 1
                    out(i + 1, j + 1) = values(j)
                Next
            Next
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function
        Public Shared Function FindWrappedDiscriminantTablePrepared(tables As IEnumerable(Of ResultTable), title As String, startsWith As Boolean, toText As Func(Of Object, String)) As Object(,)
            For Each t As ResultTable In tables
                Dim arr As Object(,) = t.returnSelf()
                If arr Is Nothing OrElse arr.GetLength(0) < 1 OrElse arr.GetLength(1) < 1 Then Continue For
                Dim candidate As String = toText(arr(0, 0))
                If startsWith Then
                    If candidate.StartsWith(title, StringComparison.OrdinalIgnoreCase) Then Return arr
                Else
                    If String.Equals(candidate, title, StringComparison.OrdinalIgnoreCase) Then Return arr
                End If
            Next
            Return Nothing
        End Function

        Public Shared Function FindDiscriminantGroupPrepared(statistics As IEnumerable(Of Global.BESHStatNG.Core.Multivariate.DiscriminantGroupStatistics), requested As String) As Global.BESHStatNG.Core.Multivariate.DiscriminantGroupStatistics
            Dim gs As Global.BESHStatNG.Core.Multivariate.DiscriminantGroupStatistics = Nothing
            For Each item As Global.BESHStatNG.Core.Multivariate.DiscriminantGroupStatistics In statistics
                If String.Equals(item.GroupLabel, requested, StringComparison.OrdinalIgnoreCase) Then
                    gs = item
                    Exit For
                End If
            Next
            Return gs
        End Function

    End Class
    Public NotInheritable Class GEEUDFsReports
        Private Sub New()
        End Sub

        Public Shared Function BuildLabeledMatrixOutput(matrix(,) As Double,
                                                  rowNames() As String,
                                                  colNames() As String,
                                                  includeHeader As Boolean) As UdfReportProjection

            If matrix Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim nRows As Integer = matrix.GetLength(0)
            Dim nCols As Integer = matrix.GetLength(1)

            If rowNames Is Nothing OrElse rowNames.Length <> nRows Then
                ReDim rowNames(nRows - 1)
                For i As Integer = 0 To nRows - 1
                    rowNames(i) = "Row" & (i + 1).ToString(CultureInfo.InvariantCulture)
                Next
            End If

            If colNames Is Nothing OrElse colNames.Length <> nCols Then
                ReDim colNames(nCols - 1)
                For j As Integer = 0 To nCols - 1
                    colNames(j) = "Col" & (j + 1).ToString(CultureInfo.InvariantCulture)
                Next
            End If

            If Not includeHeader Then
                Dim outNoHdr(nRows - 1, nCols - 1) As Object
                For i As Integer = 0 To nRows - 1
                    For j As Integer = 0 To nCols - 1
                        outNoHdr(i, j) = UdfReportProjection.SafeNumber(matrix(i, j))
                    Next
                Next
                Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(outNoHdr), UdfReportPreparation.Raw)
            End If

            Dim out(nRows, nCols) As Object
            out(0, 0) = ""

            For j As Integer = 0 To nCols - 1
                out(0, j + 1) = colNames(j)
            Next

            For i As Integer = 0 To nRows - 1
                out(i + 1, 0) = rowNames(i)
                For j As Integer = 0 To nCols - 1
                    out(i + 1, j + 1) = UdfReportProjection.SafeNumber(matrix(i, j))
                Next
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function
    End Class
    Public NotInheritable Class UdfRegressionOutputReports
        Private Sub New()
        End Sub

        Public Shared Function BuildResidualVectorOutput(vec() As Double, header As String, includeHeader As Boolean) As UdfReportProjection
            If vec Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = vec.Length
            Dim outRows As Integer = If(includeHeader, n + 1, n)
            Dim out(outRows - 1, 0) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                out(0, 0) = header
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = vec(i)
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function CategoryHeaders(prefix As String, categories() As Integer) As String()
            If categories Is Nothing Then Return New String() {}
            Dim out(categories.Length - 1) As String
            For i As Integer = 0 To categories.Length - 1
                out(i) = prefix & "(" & categories(i).ToString(CultureInfo.InvariantCulture) & ")"
            Next
            Return out
        End Function

        Public Shared Function BuildResidualMatrixOutput(mat(,) As Double, headers() As String, includeHeader As Boolean) As UdfReportProjection
            If mat Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = mat.GetLength(0)
            Dim p As Integer = mat.GetLength(1)
            Dim outRows As Integer = If(includeHeader, n + 1, n)
            Dim out(outRows - 1, p - 1) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                For j As Integer = 0 To p - 1
                    out(0, j) = headers(j)
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                For j As Integer = 0 To p - 1
                    out(r0 + i, j) = mat(i, j)
                Next
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function
    End Class
    Public NotInheritable Class SampleSizeUDFsReports
        Private Sub New()
        End Sub

        Public Shared Function MakeMetricValueTable(metric As String, value As Integer) As UdfReportProjection
            Dim out(1, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            out(1, 0) = metric
            out(1, 1) = value
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeTwoGroupTable(metric As String, nControls As Integer, nExperimental As Integer) As UdfReportProjection
            Dim out(2, 1) As Object
            out(0, 0) = "Group"
            out(0, 1) = metric
            out(1, 0) = "Controls"
            out(1, 1) = nControls
            out(2, 0) = "Experimental"
            out(2, 1) = nExperimental
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeEquivalenceTwoGroupTable(result As EquivalenceUnpairedTTestSampleSizeResult) As UdfReportProjection
            Dim out(3, 3) As Object
            out(0, 0) = "Component"
            out(0, 1) = "Controls"
            out(0, 2) = "Experimental"
            out(0, 3) = "Notes"

            out(1, 0) = "Lower bound"
            out(1, 1) = result.LowerBoundNumberOfControls
            out(1, 2) = result.LowerBoundNumberOfExperimental
            out(1, 3) = "TOST lower component"

            out(2, 0) = "Upper bound"
            out(2, 1) = result.UpperBoundNumberOfControls
            out(2, 2) = result.UpperBoundNumberOfExperimental
            out(2, 3) = "TOST upper component"

            out(3, 0) = "Final"
            out(3, 1) = result.NumberOfControls
            out(3, 2) = result.NumberOfExperimental
            out(3, 3) = "Driving bound: " & result.DrivingBound
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeIndependentProportionsTable(result As IndependentProportionsSampleSizeResult) As UdfReportProjection
            Dim out(2, 2) As Object
            out(0, 0) = "Method"
            out(0, 1) = "Controls"
            out(0, 2) = "Experimental"
            out(1, 0) = "Uncorrected chi-square"
            out(1, 1) = result.UncorrectedNumberOfControls
            out(1, 2) = result.UncorrectedNumberOfExperimental
            out(2, 0) = "Corrected chi-square / Fisher exact"
            out(2, 1) = result.CorrectedNumberOfControls
            out(2, 2) = result.CorrectedNumberOfExperimental
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeEquivalenceIndependentProportionsTable(result As EquivalenceIndependentProportionsSampleSizeResult) As UdfReportProjection
            Dim out(6, 4) As Object
            out(0, 0) = "Component"
            out(0, 1) = "Method"
            out(0, 2) = "Controls"
            out(0, 3) = "Experimental"
            out(0, 4) = "Notes"

            out(1, 0) = "Lower bound"
            out(1, 1) = "Uncorrected chi-square"
            out(1, 2) = result.LowerBoundUncorrectedNumberOfControls
            out(1, 3) = result.LowerBoundUncorrectedNumberOfExperimental
            out(1, 4) = "TOST lower component"

            out(2, 0) = "Lower bound"
            out(2, 1) = "Corrected chi-square / Fisher exact"
            out(2, 2) = result.LowerBoundCorrectedNumberOfControls
            out(2, 3) = result.LowerBoundCorrectedNumberOfExperimental
            out(2, 4) = "TOST lower component"

            out(3, 0) = "Upper bound"
            out(3, 1) = "Uncorrected chi-square"
            out(3, 2) = result.UpperBoundUncorrectedNumberOfControls
            out(3, 3) = result.UpperBoundUncorrectedNumberOfExperimental
            out(3, 4) = "TOST upper component"

            out(4, 0) = "Upper bound"
            out(4, 1) = "Corrected chi-square / Fisher exact"
            out(4, 2) = result.UpperBoundCorrectedNumberOfControls
            out(4, 3) = result.UpperBoundCorrectedNumberOfExperimental
            out(4, 4) = "TOST upper component"

            out(5, 0) = "Final"
            out(5, 1) = "Uncorrected chi-square"
            out(5, 2) = result.UncorrectedNumberOfControls
            out(5, 3) = result.UncorrectedNumberOfExperimental
            out(5, 4) = "Driving bound: " & result.DrivingBound

            out(6, 0) = "Final"
            out(6, 1) = "Corrected chi-square / Fisher exact"
            out(6, 2) = result.CorrectedNumberOfControls
            out(6, 3) = result.CorrectedNumberOfExperimental
            out(6, 4) = "Driving bound: " & result.DrivingBound
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeLogRankPlanningTable(result As LogRankSampleSizeResult) As UdfReportProjection
            Dim out(7, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            out(1, 0) = "Required events"
            out(1, 1) = result.RequiredEvents
            out(2, 0) = "Controls"
            out(2, 1) = result.NumberOfControls
            out(3, 0) = "Experimental"
            out(3, 1) = result.NumberOfExperimental
            out(4, 0) = "Total subjects"
            out(4, 1) = result.TotalNumberOfSubjects
            out(5, 0) = "Control allocation proportion"
            out(5, 1) = result.ControlAllocationProportion
            out(6, 0) = "Experimental allocation proportion"
            out(6, 1) = result.ExperimentalAllocationProportion
            out(7, 0) = "Average event proportion"
            out(7, 1) = result.AverageEventProportion
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Friend Const UnavailableAtScale As String = "Unavailable at this numeric scale"

        Public Shared Function MakeCoxPlanningTable(modelLabel As String, result As CoxEventCountPlanningResult) As UdfReportProjection
            Dim out(7, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            out(1, 0) = "Model"
            out(1, 1) = modelLabel
            out(2, 0) = "Required events"
            out(2, 1) = result.RequiredEvents
            out(3, 0) = "Estimated subjects"
            out(3, 1) = If(Double.IsNaN(result.OverallEventProportion) OrElse result.EstimatedNumberOfSubjects <= 0,
                           "Not estimated (overall event proportion not supplied)",
                           CType(result.EstimatedNumberOfSubjects, Object))
            out(4, 0) = "Overall event proportion"
            out(4, 1) = If(Double.IsNaN(result.OverallEventProportion), "Not supplied", CType(result.OverallEventProportion, Object))
            out(5, 0) = "Log hazard ratio"
            out(5, 1) = result.LogHazardRatio
            out(6, 0) = "Effective variance"
            out(6, 1) = If(Double.IsNaN(result.EffectiveVariance), CObj(UnavailableAtScale), result.EffectiveVariance)
            out(7, 0) = "R-squared with other covariates"
            out(7, 1) = result.RSquaredWithOtherCovariates
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeIccPlanningTable(result As IccHypothesisTestSampleSizeResult) As UdfReportProjection
            Dim out(5, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            out(1, 0) = "Required subjects"
            out(1, 1) = result.NumberOfSubjects
            out(2, 0) = "Observations per subject"
            out(2, 1) = result.NumberOfObservationsPerSubject
            out(3, 0) = "Null ICC"
            out(3, 1) = result.NullIcc
            out(4, 0) = "Alternative ICC"
            out(4, 1) = result.AlternativeIcc
            out(5, 0) = "Achieved power"
            out(5, 1) = result.AchievedPower
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function

        Public Shared Function MakeBlandAltmanPlanningTable(result As BlandAltmanAgreementStudyPlanningResult) As UdfReportProjection
            Dim out(6, 1) As Object
            out(0, 0) = "Metric"
            out(0, 1) = "Value"
            out(1, 0) = "Required pairs"
            out(1, 1) = result.NumberOfPairs
            out(2, 0) = "Expected SD of differences"
            out(2, 1) = result.ExpectedSdOfDifferences
            out(3, 0) = "Desired half-width"
            out(3, 1) = result.DesiredHalfWidth
            out(4, 0) = "Achieved half-width"
            out(4, 1) = If(result.AchievedHalfWidth = 0.0R, CObj(UnavailableAtScale), result.AchievedHalfWidth)
            out(5, 0) = "Alpha"
            out(5, 1) = result.Alpha
            out(6, 0) = "LoA multiplier"
            out(6, 1) = result.LoAMultiplier
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function
    End Class
    Public NotInheritable Class UdfOutputTablesReports
        Private Sub New()
        End Sub

        Public Shared Function SafeCiLabel(ci As ConfidenceIntervalResult) As String
            If ci Is Nothing Then Return "Confidence interval"
            If String.IsNullOrWhiteSpace(ci.CIlabel) Then Return "Confidence interval"
            Return ci.CIlabel
        End Function

        Public Shared Function SafeCiText(ci As ConfidenceIntervalResult) As String
            If ci Is Nothing Then Return ""
            Return ci.strConfidenceInterval(CIformat.LL_to_UL)
        End Function

        Public Shared Function BuildNamedMatrixOutput(idHeader As String, rowNames() As String, colNames() As String,
                                               mat(,) As Double, includeHeader As Boolean) As UdfReportProjection
            If mat Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = mat.GetLength(0)
            Dim p As Integer = mat.GetLength(1)
            Dim out(n - 1 + If(includeHeader, 1, 0), p) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                out(0, 0) = idHeader
                For j As Integer = 0 To p - 1
                    out(0, j + 1) = If(colNames IsNot Nothing AndAlso j < colNames.Length, colNames(j), (j + 1).ToString(CultureInfo.InvariantCulture))
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = If(rowNames IsNot Nothing AndAlso i < rowNames.Length, rowNames(i), (i + 1).ToString(CultureInfo.InvariantCulture))
                For j As Integer = 0 To p - 1
                    out(r0 + i, j + 1) = mat(i, j)
                Next
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildCaseMatrixOutput(idHeader As String, rowIds() As Integer,
                                              colNames() As String, mat(,) As Double, includeHeader As Boolean) As UdfReportProjection
            If mat Is Nothing OrElse rowIds Is Nothing Then Return UdfReportProjection.FromFault(UdfReportFault.NotAvailable)

            Dim n As Integer = mat.GetLength(0)
            Dim p As Integer = mat.GetLength(1)
            Dim out(n - 1 + If(includeHeader, 1, 0), p) As Object
            Dim r0 As Integer = 0

            If includeHeader Then
                out(0, 0) = idHeader
                For j As Integer = 0 To p - 1
                    out(0, j + 1) = If(colNames IsNot Nothing AndAlso j < colNames.Length, colNames(j), (j + 1).ToString(CultureInfo.InvariantCulture))
                Next
                r0 = 1
            End If

            For i As Integer = 0 To n - 1
                out(r0 + i, 0) = rowIds(i)
                For j As Integer = 0 To p - 1
                    out(r0 + i, j + 1) = mat(i, j)
                Next
            Next

            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.NormalizeBlanks)
        End Function

        Public Shared Function BuildSimpleNoteTable(label As String, value As String) As UdfReportProjection
            Dim out(1, 1) As Object
            out(0, 0) = label
            out(0, 1) = "Value"
            out(1, 0) = label
            out(1, 1) = value
            Return New UdfReportProjection(New Global.BESHStatNG.Core.ResultTableOutputModel(out), UdfReportPreparation.Raw)
        End Function
    End Class
    
    ' Existing Core ANOVA orchestration/report metadata; output adaptation remains at the host.
    Public NotInheritable Class ParametricUdfReports
        Private Sub New()
        End Sub

        Public Shared Function BuildOneWayAnovaTable(data()() As Double, names() As String) As Global.BESHStatNG.Core.ResultTable
            Dim mdl As New Global.BESHStatNG.Core.parametric.OneWayANOVA(data, names)
            mdl.compute()
            Dim tables = mdl.wrapResults()
            Return tables(0)
        End Function

        Public Shared Function BuildWelchAnovaTable(data()() As Double, names() As String) As Global.BESHStatNG.Core.ResultTable
            Dim mdl As New Global.BESHStatNG.Core.parametric.OneWayANOVA(data, names)
            mdl.compute()
            Dim w = mdl.WelshANOVA()

            Dim body(0, 3) As Object
            body(0, 0) = data.Length - 1
            body(0, 1) = w.DF1
            body(0, 2) = w.TestStatistics1
            body(0, 3) = w.Pvalue

            Dim t As New Global.BESHStatNG.Core.ResultTable
            t.SetBody(body)
            t.AddPvalueToFormat(4)
            t.AddHeaderLeftRow({"Welch ANOVA"})
            t.AddHeaderTopRow({"Source", "df numerator", "df denominator", "F", "P-value"})
            Return t
        End Function

        ' Invalid selectors are resolved only AFTER construction/compute, as originally.
        ' wrapResults always supplies a non-null List in the pinned Core engine.
        Public Shared Function BuildOneWayMcpTables(data()() As Double, names() As String, which As String, alphaValue As Double, ByRef stackAll As Boolean) As List(Of Global.BESHStatNG.Core.ResultTable)
            Dim mdl As New Global.BESHStatNG.Core.parametric.OneWayANOVA(data, names)
            mdl.compute()
            stackAll = False
            Select Case LegacyUdfText.CaseToken(which, New String() {"", "TUKEY", "TUKEYKRAMER", "TUKEY-KRAMER", "TK", "GAMESHOWELL", "GAMES-HOWELL", "GH", "GAMES", "LSD", "FISHER", "FISHERLSD", "FISHER-LSD", "BONF", "BONFERRONI", "ALL", "BOTH"})
                Case "", "TUKEY", "TUKEYKRAMER", "TUKEY-KRAMER", "TK"
                    mdl.TukeyKramer(alphaValue)
                Case "GAMESHOWELL", "GAMES-HOWELL", "GH", "GAMES"
                    Try
                        mdl.GamesHowell(alphaValue)
                    Catch ex As Global.BESHStatNG.Core.parametric.GamesHowellUnavailableException When ex.Reason <> Global.BESHStatNG.Core.parametric.GamesHowellUnavailableReason.UnsupportedDesign
                        Return GamesHowellUnavailableTablesC9(mdl.wrapResults()(0), ex.Message)
                    End Try
                Case "LSD", "FISHER", "FISHERLSD", "FISHER-LSD"
                    mdl.FisherLSD(False, alphaValue)
                Case "BONF", "BONFERRONI"
                    mdl.FisherLSD(True, alphaValue)
                Case "ALL", "BOTH"
                    mdl.FisherLSD(False, alphaValue)
                    mdl.FisherLSD(True, alphaValue)
                    mdl.TukeyKramer(alphaValue)
                    Try
                        mdl.GamesHowell(alphaValue)
                    Catch ex As Global.BESHStatNG.Core.parametric.GamesHowellUnavailableException When ex.Reason <> Global.BESHStatNG.Core.parametric.GamesHowellUnavailableReason.UnsupportedDesign
                        Return GamesHowellUnavailableTablesC9(mdl.wrapResults()(0), ex.Message)
                    End Try
                    stackAll = True
                Case Else
                    Return Nothing
            End Select
            Return mdl.wrapResults()
        End Function

        ' Existing worksheet unavailable shape. Never publishes partial GH pairs.
        Private Shared Function GamesHowellUnavailableTablesC9(summary As Global.BESHStatNG.Core.ResultTable, reason As String) As List(Of Global.BESHStatNG.Core.ResultTable)
            Dim table As New Global.BESHStatNG.Core.ResultTable()
            Dim values(2, 1) As Object
            values(0, 0) = "Availability" : values(0, 1) = "Unavailable"
            values(1, 0) = "Reason" : values(1, 1) = reason
            values(2, 0) = "Policy" : values(2, 1) = "Bounded Games-Howell numerical/work policy; no partial pair grid."
            table.SetBody(values)
            table.AddHeaderTopRow({"Games-Howell status", "Value"})
            Return New List(Of Global.BESHStatNG.Core.ResultTable) From {summary, table}
        End Function
    End Class
