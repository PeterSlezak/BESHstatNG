Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Security.Cryptography
Imports BESHStatNG.Core.Nca
Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Excel.Common.Nca
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class NcaDownloadableExampleTests
    <TestMethod>
    Public Sub InterleavedDownloadMatchesBilingualExposureAndTerminalExpectations()
        Dim dataPath = Path.Combine(AppContext.BaseDirectory, "TestData", "PkNca")
        Dim csvPath = Path.Combine(dataPath, "interleaved.csv")
        Assert.AreEqual("2CA692585335DCC6A0F4BA70F934D4255C04BA12DA8150AB06D6FC9084C698C7",
                        Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(csvPath))))
        Dim lines = File.ReadAllLines(csvPath)
        Assert.AreEqual(14, lines.Length)
        Assert.AreEqual("Subject,Period,Treatment,Analyte,Time,Concentration", lines(0))
        Dim fields = lines.Skip(1).Select(Function(line) line.Split(","c)).ToArray()
        Dim source = fields.Select(Function(cells, index)
                                       Dim row = index + 2
                                       Return New NcaSourceRow With {
                                           .Row = row, .Address = $"Example!A{row}:F{row}",
                                           .Subject = cells(0), .Period = Number(cells(1)), .Treatment = cells(2), .Analyte = cells(3),
                                           .Time = Number(cells(4)), .Concentration = Number(cells(5))
                                       }
                                   End Function).ToArray()
        Dim validation = NcaWorksheet.Validate(
            New NcaCapture With {
                .Rows = source, .Complete = True, .HasHeader = True, .Source = "Example!A1:F14",
                .ProfileColumns = New NcaProfileColumns("Example", 1, 2, 3, 4)
            },
            New NcaWorksheetOptions With {
                .Dose = 40, .DoseUnit = "mg", .Route = NcaRoute.EV, .TimeUnit = "h", .ConcentrationUnit = "mg/L",
                .Integration = NcaIntegration.Linear, .Keyed = True
            })
        Assert.IsTrue(validation.CanRun)
        Assert.IsTrue(validation.HasHeader)
        Dim run = NcaWorksheet.Run(validation)
        Dim report = NcaWorksheet.AnalysisReport(run)
        Dim summary = Table(report, "nca-summary")
        CollectionAssert.AreEqual({"A", "B", "C"},
                                  Enumerable.Range(2, 3).Select(Function(row) DirectCast(summary.ValueAt(row, 1), String)).ToArray())
        Assert.IsNotNull(run.Results(0))
        Assert.IsNotNull(run.Results(1))
        Assert.IsNull(run.Results(2))
        Assert.AreEqual("duplicate-time", summary.ValueAt(4, 7))
        Assert.IsNull(summary.ValueAt(4, 20))
        Assert.AreEqual("duplicate-time", summary.ValueAt(4, 21))

        Dim samples = Table(report, "nca-samples")
        CollectionAssert.AreEqual({2, 5, 8, 11, 13, 14}, PhysicalRows(samples, 1))
        CollectionAssert.AreEqual({3, 6, 9, 12}, PhysicalRows(samples, 2))
        CollectionAssert.AreEqual({4, 7, 10}, PhysicalRows(samples, 3))
        Dim duplicate = Enumerable.Range(2, samples.RowCount - 2).
            Single(Function(row) Object.Equals(samples.ValueAt(row, 0), 3) AndAlso Object.Equals(samples.ValueAt(row, 1), 10))
        Assert.AreEqual("duplicate-time", samples.ValueAt(duplicate, 7))

        Dim a = Contributions(fields, "A")
        Dim b = Contributions(fields, "B")
        CollectionAssert.AreEqual({2D, 3D, 1.5D, 0.75D, 0.375D}, a)
        CollectionAssert.AreEqual({0.5D, 1.5D, 2.5D}, b)
        Assert.AreEqual(CDbl(a.Sum()), Metric(run.Results(0), "auct").Value.Value, 1.0E-12)
        Assert.AreEqual(CDbl(b.Sum()), Metric(run.Results(1), "auct").Value.Value, 1.0E-12)
        CollectionAssert.AreEqual({8, 11, 13, 14}, run.Results(0).Terminal.Rows.ToArray())
        Assert.AreEqual(Math.Log(2), run.Results(0).Terminal.LambdaZ.Value, 1.0E-12)
        Assert.AreEqual("too-few-terminal-points", run.Results(1).Terminal.Status)
        Assert.IsFalse(run.Results(1).Terminal.LambdaZ.HasValue)

        Dim english = File.ReadAllText(Path.Combine(dataPath, "pk-nca.md"))
        Dim slovak = File.ReadAllText(Path.Combine(dataPath, "pk-nca-sk.md"))
        Dim sk = CultureInfo.GetCultureInfo("sk-SK")
        StringAssert.Contains(english, $"AUCt {a.Sum().ToString("0.###", CultureInfo.InvariantCulture)} mg·h/L")
        StringAssert.Contains(english, $"AUCt {b.Sum().ToString("0.###", CultureInfo.InvariantCulture)} mg·h/L")
        StringAssert.Contains(slovak, $"AUCt {a.Sum().ToString("0.###", sk)} mg·h/L")
        StringAssert.Contains(slovak, $"AUCt {b.Sum().ToString("0.###", sk)} mg·h/L")
        Console.WriteLine("Interleaved profile exposure in mg·h/L " &
                          $"A={a.Sum().ToString(CultureInfo.InvariantCulture)}, B={b.Sum().ToString(CultureInfo.InvariantCulture)}, C=duplicate-time")
    End Sub

    Private Shared Function Number(cell As String) As Double
        Return Double.Parse(cell, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function Contributions(rows As String()(), subject As String) As Decimal()
        Dim profile = rows.Where(Function(row) row(0) = subject).ToArray()
        Return profile.Zip(profile.Skip(1), Function(left, right) (Exact(right(4)) - Exact(left(4))) *
                                                                  (Exact(right(5)) + Exact(left(5))) / 2D).ToArray()
    End Function

    Private Shared Function Exact(cell As String) As Decimal
        Return Decimal.Parse(cell, CultureInfo.InvariantCulture)
    End Function

    Private Shared Function PhysicalRows(samples As OutputTableArtifact, profile As Integer) As Integer()
        Return Enumerable.Range(2, samples.RowCount - 2).
            Where(Function(row) Object.Equals(samples.ValueAt(row, 0), profile) AndAlso samples.ValueAt(row, 1) IsNot Nothing).
            Select(Function(row) CInt(samples.ValueAt(row, 1))).ToArray()
    End Function

    Private Shared Function Table(report As OutputDocument, id As String) As OutputTableArtifact
        Return report.Artifacts.OfType(Of OutputTableArtifact).Single(Function(tableArtifact) tableArtifact.Id = id)
    End Function

    Private Shared Function Metric(result As NcaResult, id As String) As NcaMetric
        Return result.Metrics.Single(Function(item) item.Id = id)
    End Function
End Class
