Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Linq
Imports BESHStatNG.Core.Multivariate
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass, DoNotParallelize>
Public Class DiscriminantInputFrameTests
    <TestMethod>
    Public Sub CapturedFrameRetainsPhysicalRowsAndDiagnosesOnlyAdmittedClassCollisions()
        Dim options As New DiscriminantInputAnalysisOptions With {
            .GroupingColumnIndex = 0,
            .PredictorColumnIndices = {1},
            .LabelColumnIndex = 2,
            .Model = New MultivariateDiscriminantOptions With {.Missing = ClusterMissingValuePolicy.ListwiseDeletion}
        }

        Dim refusal = DiscriminantInputApplicationService.PrepareFrame(Frame(SpreadsheetCellValue.NumberCell(3)), options)
        Dim collision = refusal.Validation.Issues.Single()
        Assert.AreEqual("discriminant.class-collision", collision.Code)
        Assert.AreEqual(16, collision.WorksheetRow)
        Assert.AreEqual(8, collision.WorksheetColumn)
        StringAssert.Contains(collision.Message, "H14, H16")
        Assert.IsNull(refusal.Request)

        Dim admitted = DiscriminantInputApplicationService.PrepareFrame(Frame(SpreadsheetCellValue.BlankCell()), options)
        Assert.IsTrue(admitted.Validation.IsValid)
        CollectionAssert.AreEqual({13, 14, 16, 19, 21, 24}, admitted.SelectedRows.ToArray())
        CollectionAssert.AreEqual({16}, admitted.ExcludedRows.ToArray())
        CollectionAssert.AreEqual({13, 14, 19, 21, 24}, admitted.RetainedRows.ToArray())
        CollectionAssert.AreEqual({16, 17, 22, 24, 27}, admitted.Matrix.Rows.Select(Function(row) row.WorksheetRow).ToArray())
        Assert.AreEqual(8, admitted.GroupingColumn.WorksheetColumn)
        Assert.AreEqual(14, admitted.Matrix.Columns.Single().WorksheetColumn)
        Assert.AreEqual(4, admitted.LabelColumn.WorksheetColumn)
        Assert.AreEqual("same caption", admitted.Matrix.Rows(0).Label.TextValue)
        CollectionAssert.AreEqual({"001", "1"}, admitted.Classes.Select(Function(item) item.Label).ToArray())
        CollectionAssert.AreEqual({2, 3}, admitted.Classes.Select(Function(item) item.Count).ToArray())
        Assert.AreEqual(SpreadsheetCellKind.Text, admitted.Classes(0).Source.Kind)
        Assert.AreEqual(SpreadsheetCellKind.Number, admitted.Classes(1).Source.Kind)

        Dim errored = DiscriminantInputApplicationService.PrepareFrame(
            Frame(SpreadsheetCellValue.ErrorCell("#N/A", "native-na")), options)
        Dim issue = errored.Validation.Issues.Single()
        Assert.AreEqual("discriminant.cell-error", issue.Code)
        Assert.AreEqual(19, issue.WorksheetRow)
        Assert.AreEqual(14, issue.WorksheetColumn)
        StringAssert.Contains(issue.Message, "native-na")
        Assert.IsNull(errored.Request)
    End Sub

    Private Shared Function Frame(thirdPredictor As SpreadsheetCellValue) As SpreadsheetRectangularDataFrameInput
        Dim columns = {New SpreadsheetFrameColumn("Column 1", 1, 8),
                       New SpreadsheetFrameColumn("Column 2", 2, 14),
                       New SpreadsheetFrameColumn("Column 3", 3, 4)}
        Dim rows As IReadOnlyList(Of SpreadsheetFrameCell)() = {
            Cells(1, 12, SpreadsheetCellValue.TextCell("Class"), SpreadsheetCellValue.TextCell("Predictor"), "Case"),
            Cells(2, 13, SpreadsheetCellValue.TextCell("001"), SpreadsheetCellValue.NumberCell(1), "same caption"),
            Cells(3, 14, SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(2), "same caption"),
            Cells(4, 16, SpreadsheetCellValue.TextCell("1"), thirdPredictor, "same caption"),
            Cells(5, 19, SpreadsheetCellValue.TextCell("001"), SpreadsheetCellValue.NumberCell(4), "same caption"),
            Cells(6, 21, SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(5), "same caption"),
            Cells(7, 24, SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(6), "same caption")
        }
        Return New SpreadsheetRectangularDataFrameInput(columns, rows, "Synthetic.xlsx", "Data", "sheet-1")
    End Function

    Private Shared Function Cells(selectedRow As Integer, groupRow As Integer, groupCell As SpreadsheetCellValue,
                                  predictorCell As SpreadsheetCellValue, label As String) As IReadOnlyList(Of SpreadsheetFrameCell)
        Return {New SpreadsheetFrameCell(groupCell, selectedRow, 1, groupRow, 8),
                New SpreadsheetFrameCell(predictorCell, selectedRow, 2, groupRow + 3, 14),
                New SpreadsheetFrameCell(SpreadsheetCellValue.TextCell(label), selectedRow, 3, groupRow, 4)}
    End Function
End Class
