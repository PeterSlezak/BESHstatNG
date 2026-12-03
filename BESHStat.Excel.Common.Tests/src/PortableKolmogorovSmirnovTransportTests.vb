Option Explicit On
Option Strict On

Imports System
Imports System.IO
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableKolmogorovSmirnovTransportTests
    Private Shared Sub Capture(name As String, json As String)
        Dim destination = Environment.GetEnvironmentVariable("BESH_TYPED_CAPTURE")
        If String.IsNullOrEmpty(destination) Then Return
        Dim runtime = If(GetType(Object).Assembly.GetName().Name = "mscorlib", "net48", "net10")
        Dim folder = Path.Combine(destination, runtime)
        Directory.CreateDirectory(folder)
        File.WriteAllText(Path.Combine(folder, "ks-" & name & ".json"), json, New System.Text.UTF8Encoding(False))
    End Sub

    Private Shared Sub Bits(expected As Double(), actual As Double())
        Assert.AreEqual(expected.Length, actual.Length)
        For i = 0 To expected.Length - 1
            Assert.AreEqual(BitConverter.DoubleToInt64Bits(expected(i)), BitConverter.DoubleToInt64Bits(actual(i)), "IEEE slot " & i)
        Next
    End Sub

    Private Shared Function Roundtrip(source As KolmogorovSmirnovPlotSpec, name As String) As KolmogorovSmirnovPlotSpec
        Dim json = PortableOutputCodec.WriteKolmogorovSmirnovPlot(source)
        Dim actual = PortableOutputCodec.ReadKolmogorovSmirnovPlot(json)
        Assert.AreEqual(json, PortableOutputCodec.WriteKolmogorovSmirnovPlot(actual), "All explicit stored fields must retain exact bit/text/order representations.")
        Assert.AreEqual(source.Available, actual.Available) : Assert.AreEqual(source.Diagnostic, actual.Diagnostic)
        Assert.AreEqual(source.AccessibleDescription(), actual.AccessibleDescription())
        Assert.AreEqual(source.CalibrationAvailable, actual.CalibrationAvailable) : Assert.AreEqual(source.DecisionAvailable, actual.DecisionAvailable)
        Assert.AreEqual(source.Reject, actual.Reject)
        If source.Statistic IsNot Nothing Then
            Bits(source.Statistic.OriginalValues, actual.Statistic.OriginalValues)
            Bits(source.Statistic.SortedValues, actual.Statistic.SortedValues)
            Bits(source.Statistic.CdfValues, actual.Statistic.CdfValues)
            CollectionAssert.AreEqual(source.Statistic.SortedOrdinals, actual.Statistic.SortedOrdinals)
        End If
        For i = 0 To source.Series.Count - 1
            Bits(source.Series(i).Payload.XValues, actual.Series(i).Payload.XValues)
            Bits(source.Series(i).Payload.YValues, actual.Series(i).Payload.YValues)
            Assert.AreEqual(source.Series(i).Weight, actual.Series(i).Weight)
            Assert.AreEqual(source.Series(i).Kind, actual.Series(i).Kind)
        Next
        Capture(name, json)
        Return actual
    End Function

    <DataTestMethod>
    <DataRow("ordinary")><DataRow("ties")><DataRow("constant")><DataRow("statistic-only")><DataRow("saturated")>
    Public Sub FixedAndStatisticOnlyActualProducersRetainStoredInference(name As String)
        Dim values As Double() = {4, 1, 3, 2, 5}
        Dim cdf As IFixedContinuousCdf = New FixedUniformCdf(0, 6)
        If name = "ties" Then values = {4, 1, 1, 2, 4}
        If name = "constant" Then values = {2, 2, 2, 2, 2}
        If name = "saturated" Then
            values = {-40, -39, 38, 39, 40} : cdf = New FixedNormalCdf(0, 1)
        End If
        Dim statistic = If(name = "statistic-only", KolmogorovSmirnov.ComputeStatistic(values, cdf), KolmogorovSmirnov.Compute(values, cdf))
        Dim source = KolmogorovSmirnovPlotSpec.Build(statistic, "group", "Group " & ChrW(0) & ChrW(&HD800), "Fixed", statistic.CalibrationMethod, statistic.PValue)
        Dim actual = Roundtrip(source, name)
        Assert.IsTrue(actual.Statistic.StatisticAvailable)
        If name = "statistic-only" OrElse name = "saturated" Then
            Assert.IsFalse(actual.CalibrationAvailable) : Assert.IsFalse(actual.PValue.HasValue)
        End If
        If name = "constant" Then Assert.IsTrue(actual.Statistic.HasTies)
    End Sub

    <TestMethod>
    Public Sub MissingAndInvalidSamplesRetainUnavailableStateAndRawNonfiniteBits()
        Roundtrip(KolmogorovSmirnovPlotSpec.Build(Nothing, Nothing, Nothing, Nothing, Nothing, Nothing), "missing")
        Dim invalid = KolmogorovSmirnov.Compute({BitConverter.Int64BitsToDouble(&H7FF8000000000031L), -0.0R}, New FixedNormalCdf(0, 1))
        Dim result = Roundtrip(KolmogorovSmirnovPlotSpec.Build(invalid, "invalid", "Bad sample", "Fixed", invalid.CalibrationMethod, invalid.PValue), "invalid")
        Assert.IsFalse(result.Available) : Assert.IsFalse(result.Statistic.StatisticAvailable)
        Assert.AreEqual(&H7FF8000000000031L, BitConverter.DoubleToInt64Bits(result.Statistic.OriginalValues(0)))
    End Sub

    <DataTestMethod>
    <DataRow("ordinary")><DataRow("ties")><DataRow("constant")><DataRow("budget-unavailable")><DataRow("large-offset")><DataRow("invalid-alpha")>
    Public Sub ActualRefittedMonteCarloRetainsCalibrationFitAndReferenceIdentity(name As String)
        Dim values As Double() = {-2, -1, 0, 1, 3}
        If name = "ties" Then values = {1, 1, 2, 3, 4}
        If name = "constant" Then values = {2, 2, 2, 2, 2}
        If name = "large-offset" Then values = {1000000000000.0R, 1000000000000.001R, 1000000000000.003R, 1000000000000.004R, 1000000000000.008R}
        Dim session As New FittedNormalKsSession(If(name = "budget-unavailable" OrElse name = "large-offset", 0L, 20000000L))
        Dim fitted = FittedNormalKs.Compute(values, New FittedNormalKsOptions(1999, 2731263UI), alpha:=If(name = "invalid-alpha", Double.NaN, 0.05R), session:=session)
        Dim source = KolmogorovSmirnovPlotSpec.Build(fitted.Statistic, "refitted", name, fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, fitted:=fitted)
        Dim count = session.GeneratedObservationCount, actual = Roundtrip(source, "refitted-" & name)
        Assert.AreEqual(count, session.GeneratedObservationCount, "Decode must not run a simulation.")
        If fitted.Statistic IsNot Nothing Then Assert.AreSame(actual.Statistic, actual.FittedResult.Statistic)
        Assert.AreEqual(fitted.CalibrationAvailable, actual.FittedResult.CalibrationAvailable)
        Assert.AreEqual(fitted.PValue, actual.FittedResult.PValue) : Assert.AreEqual(fitted.UncertaintyLower, actual.FittedResult.UncertaintyLower)
        Assert.AreEqual(fitted.UncertaintyUpper, actual.FittedResult.UncertaintyUpper) : Assert.AreEqual(fitted.Exceedances, actual.FittedResult.Exceedances)
        If fitted.Fit IsNot Nothing Then
            Bits({fitted.Fit.Origin, fitted.Fit.Scale, fitted.Fit.ScaledMean, fitted.Fit.ScaledStandardDeviation, fitted.Fit.Mean, fitted.Fit.StandardDeviation},
                {actual.Fit.Origin, actual.Fit.Scale, actual.Fit.ScaledMean, actual.Fit.ScaledStandardDeviation, actual.Fit.Mean, actual.Fit.StandardDeviation})
        End If
    End Sub

    <TestMethod>
    Public Sub NearAlphaStoredWilsonUncertaintyIsTransportedWithoutRecalibration()
        Dim session As New FittedNormalKsSession(), values As Double() = {-2, -1, 0, 1, 3}, options As New FittedNormalKsOptions(1999, 17UI)
        Dim first = FittedNormalKs.Compute(values, options, session:=session)
        Assert.IsTrue(first.PValue.HasValue)
        Dim fitted = FittedNormalKs.Compute(values, options, alpha:=first.PValue.Value, session:=session)
        Assert.IsTrue(fitted.NearAlpha)
        Dim actual = Roundtrip(KolmogorovSmirnovPlotSpec.Build(fitted.Statistic, "boundary", "Near alpha", fitted.NullMode,
            fitted.CalibrationMethod, fitted.PValue, fitted:=fitted), "refitted-near-alpha")
        Assert.IsTrue(actual.FittedResult.NearAlpha) : Assert.IsTrue(actual.FittedResult.DecisionAvailable)
    End Sub

    <TestMethod>
    Public Sub UnavailableReferenceMismatchRetainsDistinctStoredStatistics()
        Dim fitted = FittedNormalKs.Compute({-2.0R, -1, 0, 1, 2}, New FittedNormalKsOptions(1999), session:=New FittedNormalKsSession(0))
        Dim other = KolmogorovSmirnov.ComputeStatistic({1.0R, 2, 3, 4, 5}, New FixedUniformCdf(0, 6))
        Dim source = KolmogorovSmirnovPlotSpec.Build(other, "mismatch", "Mismatch", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, fitted:=fitted)
        Dim actual = Roundtrip(source, "reference-mismatch")
        Assert.IsFalse(actual.Available) : Assert.AreNotSame(actual.Statistic, actual.FittedResult.Statistic)
        Bits(fitted.Statistic.OriginalValues, actual.FittedResult.Statistic.OriginalValues)
    End Sub

    <TestMethod>
    Public Sub CustomNullDescriptionAndGeometryNeverActivateAnEvaluatorOnRead()
        Dim cdf As New CountedNull(), statistic = KolmogorovSmirnov.ComputeStatistic({0.2R, 0.4R, 0.7R}, cdf)
        Dim source = KolmogorovSmirnovPlotSpec.Build(statistic, "custom", "Custom", "Externally supplied", statistic.CalibrationMethod,
            Nothing, AddressOf cdf.Evaluate)
        Assert.IsTrue(source.Available)
        Dim calls = cdf.Calls, actual = Roundtrip(source, "custom-null-description")
        Assert.AreEqual(calls, cdf.Calls)
        Assert.AreEqual("External continuous null", actual.Statistic.NullIdentity) : Assert.IsNull(actual.Statistic.NullParameters)
        Assert.AreEqual("Independently specified", actual.Statistic.NullProvenance)
        Dim copied = actual.Statistic.OriginalValues : copied(0) = 999
        Assert.AreEqual(0.2R, actual.Statistic.OriginalValues(0))
        Dim invalid = KolmogorovSmirnov.ComputeStatistic({0.2R, 0.4R, 0.7R}, New CountedNull(True))
        Dim unavailable = Roundtrip(KolmogorovSmirnovPlotSpec.Build(invalid, "missing-description", "Missing description", "Custom", invalid.CalibrationMethod,
            invalid.PValue), "null-descriptor-unavailable")
        Assert.IsFalse(unavailable.Available)
        Assert.IsNull(unavailable.Statistic.NullIdentity) : Assert.IsNull(unavailable.Statistic.NullProvenance)
    End Sub

    <TestMethod>
    Public Sub MalformedKsShapesReferencesAndDerivedFieldsAreRejected()
        Dim statistic = KolmogorovSmirnov.Compute({4.0R, 1, 3, 2, 5}, New FixedUniformCdf(0, 6))
        Dim json = PortableOutputCodec.WriteKolmogorovSmirnovPlot(KolmogorovSmirnovPlotSpec.Build(statistic, "id", "group", "Fixed", statistic.CalibrationMethod, statistic.PValue))
        Dim cases = {json.Replace("""version"":1", """version"":2"), json & "{}",
            json.Replace("""ordinals"":[2,4,3,1,5]", """ordinals"":[2,2,3,1,5]"),
            json.Replace("""kind"":3", """kind"":2"), json.Replace("""n"":5", """n"":2147483647"),
            json.Replace("""d"":""" & BitConverter.DoubleToInt64Bits(statistic.D).ToString("X16") & """", """d"":""0000000000000000""")}
        For i = 0 To cases.Length - 1
            Dim invalid = cases(i)
            Assert.AreNotEqual(json, invalid, "Negative fixture must mutate a real member.")
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadKolmogorovSmirnovPlot(invalid), "Invalid fixture " & i)
        Next
        Assert.ThrowsException(Of ArgumentNullException)(Sub() PortableOutputCodec.ReadKolmogorovSmirnovPlot(Nothing))
    End Sub

    <TestMethod>
    Public Sub ForgedSuccessfulCalibrationCannotBypassCoreDomainOrCurrentVersion()
        Dim fitted = FittedNormalKs.Compute({-2.0R, -1, 0, 1, 3}, New FittedNormalKsOptions(1999, 17UI))
        Assert.IsTrue(fitted.CalibrationAvailable)
        Dim json = PortableOutputCodec.WriteKolmogorovSmirnovPlot(KolmogorovSmirnovPlotSpec.Build(fitted.Statistic, "id", "group",
            fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, fitted:=fitted))
        Dim alpha = BitConverter.DoubleToInt64Bits(fitted.Alpha).ToString("X16")
        Dim version = Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(fitted.Version))
        Dim fittedAlphaPrefix = """version"":""" & version & """,""alpha"":"""
        Dim adjacentAlpha = (BitConverter.DoubleToInt64Bits(fitted.Alpha) + 1L).ToString("X16")
        Dim cases = {json.Replace(fittedAlphaPrefix & alpha & """", fittedAlphaPrefix & "7FF8000000000031"""),
            json.Replace(fittedAlphaPrefix & alpha & """", fittedAlphaPrefix & adjacentAlpha & """"),
            json.Replace("""n"":5", """n"":4"), json.Replace("""n"":5", """n"":10001"),
            json.Replace("""b"":1999", """b"":2000"), json.Replace("""seed"":""17""", """seed"":""0"""),
            json.Replace("""version"":""" & version & """", """version"":""" & Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes("future-calibration-version")) & """")}
        For i = 0 To cases.Length - 1
            Dim invalid = cases(i)
            Assert.AreNotEqual(json, invalid, "Negative fixture must mutate an existing field.")
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadKolmogorovSmirnovPlot(invalid), "Invalid calibrated fixture " & i)
        Next
    End Sub

    <TestMethod>
    Public Sub UncalibratedFittedStatisticAlsoKeepsItsOwnAlphaDistinctFromAnUnrelatedRoot()
        Dim fitted = FittedNormalKs.Compute({-2.0R, -1, 0, 1, 3}, New FittedNormalKsOptions(1999, 17UI), session:=New FittedNormalKsSession(0))
        Dim source = KolmogorovSmirnovPlotSpec.Build(fitted.Statistic, "id", "group", fitted.NullMode, fitted.CalibrationMethod, fitted.PValue, fitted:=fitted)
        Dim json = PortableOutputCodec.WriteKolmogorovSmirnovPlot(source)
        Dim version = Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(fitted.Version))
        Dim prefix = """version"":""" & version & """,""alpha"":"""
        Dim alpha = BitConverter.DoubleToInt64Bits(fitted.Alpha).ToString("X16")
        Dim invalid = json.Replace(prefix & alpha & """", prefix & "7FF8000000000031""")
        Assert.AreNotEqual(json, invalid)
        Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadKolmogorovSmirnovPlot(invalid))
    End Sub

    <TestMethod>
    Public Sub IgnoredMetadataStillRequiresJsonNumberGrammarWithoutBinary64Conversion()
        Dim json = PortableOutputCodec.WriteKolmogorovSmirnovPlot(KolmogorovSmirnovPlotSpec.Build(Nothing, Nothing, Nothing, Nothing, Nothing, Nothing))
        For Each token In {"NaN", "Infinity", "-Infinity", "+1", "01", "1.", "1e", "--1"}
            Dim invalid = json.Insert(1, """futureNumber"":" & token & ",")
            Assert.ThrowsException(Of FormatException)(Sub() PortableOutputCodec.ReadKolmogorovSmirnovPlot(invalid), token)
        Next
        For Each token In {"-0", "0", "12", "1.25", "-2E-3", "1e9999"}
            Dim extended = json.Insert(1, """futureNumber"":" & token & ",")
            Assert.AreEqual(json, PortableOutputCodec.WriteKolmogorovSmirnovPlot(PortableOutputCodec.ReadKolmogorovSmirnovPlot(extended)), token)
        Next
    End Sub

    Private NotInheritable Class CountedNull
        Implements IFixedContinuousCdf
        Public Calls As Integer
        Private ReadOnly _missingDescription As Boolean
        Public Sub New(Optional missingDescription As Boolean = False)
            _missingDescription = missingDescription
        End Sub
        Public ReadOnly Property Identity As String Implements IFixedContinuousCdf.Identity
            Get
                Return If(_missingDescription, Nothing, "External continuous null")
            End Get
        End Property
        Public ReadOnly Property ParameterDescription As String Implements IFixedContinuousCdf.ParameterDescription
            Get
                Return Nothing
            End Get
        End Property
        Public ReadOnly Property Provenance As String Implements IFixedContinuousCdf.Provenance
            Get
                Return If(_missingDescription, Nothing, "Independently specified")
            End Get
        End Property
        Public ReadOnly Property IsContinuous As Boolean Implements IFixedContinuousCdf.IsContinuous
            Get
                Return True
            End Get
        End Property
        Public Function Evaluate(x As Double) As Double Implements IFixedContinuousCdf.Evaluate
            Calls += 1
            Return Math.Max(0, Math.Min(1, x))
        End Function
    End Class
End Class
