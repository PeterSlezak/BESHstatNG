Option Explicit On
Option Strict On

Imports System
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports BESHStatNG.Core
Imports BESHStatNG.Core.regression
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PriorWeightedGlmReferenceTests
    ' Independent installed R/base-stats weighted score/objective/information references.
    ' The historical workflow controls remain epsilon=1E-6. These prospective root
    ' anchors explicitly use valid stricter controls; they do not rebless old snapshots.
    Private NotInheritable Class Reference
        Public File As String
        Public Beta(), SE(), Lower95(), Upper95(), Lower97(), Upper97() As Double
        Public RawCovariance(,), Samples(,) As Double
        Public ReportScale, CoefficientScale, LogLikelihood, UnscaledLogLikelihood As Double
    End Class

    Private Shared Function Expected(design As String) As Reference
        Select Case design
            Case "GaussianIdentity"
                Return New Reference With {.File = "glm_gaussian_full.csv", .Beta = {2.0225893856878772R, 1.4705097944526759R, 0.53559605533391608R}, .SE = {0.077948111688622271R, 0.080686272915290985R, 0.074795529428858157R},
                    .RawCovariance = New Double(,) {{0.0026674444216877079R, -2.5300864724186588E-05R, 3.8956684005130284E-05R}, {-2.5300864724186588E-05R, 0.0028581399575143026R, -0.00025376874750665903R}, {3.8956684005130291E-05R, -0.00025376874750665908R, 0.0024560401549792638R}},
                    .ReportScale = 1.4429801099983981R, .CoefficientScale = 2.277801204186916R, .LogLikelihood = -399.07344529014853R, .UnscaledLogLikelihood = -407.94267688597034R,
                    .Lower95 = {1.869813894115272R, 1.312367605491936R, 0.38899951144874839R}, .Upper95 = {2.1753648772604826R, 1.6286519834134159R, 0.68219259921908382R}, .Lower97 = {1.8534349385615114R, 1.2954132899960413R, 0.37328299663400821R}, .Upper97 = {2.1917438328142431R, 1.6456062989093105R, 0.69790911403382394R},
                    .Samples = New Double(,) {{0.55707958099209698R, 0.55707958099209698R, 0.37349765110790301R, 0.37349765110790301R, 0.37349765110790301R, 0.024984151863742074R, 0.37825270064872552R, 0.37825270064872552R, 0.00084690639371144878R}, {1.7815765718945147R, 1.7815765718945147R, -2.2825733885945145R, -2.2825733885945145R, -2.2825733885945145R, 0.0077335043190780457R, -2.2914510591148183R, -2.2914510591148183R, 0.0094533900504016541R}, {3.0714445797688321R, 3.0714445797688321R, -1.780544097768832R, -1.780544097768832R, -1.780544097768832R, 0.0075417365054055528R, -1.7872965127755596R, -1.7872965127755596R, 0.0056075185533758032R}}}
            Case "GaussianLog"
                Return New Reference With {.File = "glm_gaussian_full.csv", .Beta = {0.57060455882369454R, 0.54684049602513007R, 0.20191975783752392R}, .SE = {0.054218568231489843R, 0.039201968070162525R, 0.037809916909153397R},
                    .RawCovariance = New Double(,) {{0.0010470007245179686R, -0.00054537364630894629R, -0.00023338879664042041R}, {-0.0005453736463089464R, 0.000547351904772327R, 2.3731440866048018E-05R}, {-0.00023338879664042047R, 2.3731440866048051E-05R, 0.00050916945026998012R}},
                    .ReportScale = 1.8060706317013717R, .CoefficientScale = 2.8076896913572948R, .LogLikelihood = -427.12882876357276R, .UnscaledLogLikelihood = -452.78435631628759R,
                    .Lower95 = {0.46433811779664691R, 0.47000605048452238R, 0.12781368243713126R}, .Upper95 = {0.67687099985074217R, 0.62367494156573777R, 0.27602583323791657R}, .Lower97 = {0.45294536561812648R, 0.46176868233369323R, 0.11986882097569837R}, .Upper97 = {0.6882637520292626R, 0.63191230971656698R, 0.28397069469934944R},
                    .Samples = New Double(,) {{1.0486833961685702R, 0.047535468957608823R, -0.11810616406857022R, -0.11810616406857022R, -0.11810616406857022R, 0.0082437433251328438R, -0.1185960132518537R, -0.1185960132518537R, 2.1577628258391573E-05R}, {1.6765239274282984R, 0.51672255907299847R, -2.1775207441282984R, -2.1775207441282984R, -2.1775207441282984R, 0.0088494249305711998R, -2.1872200700857358R, -2.1872200700857358R, 0.0078832335192760179R}, {2.6569750882901313R, 0.97718829085496139R, -1.3660746062901312R, -1.3660746062901312R, -1.3660746062901312R, 0.0085522239244984997R, -1.3719538315849773R, -1.3719538315849773R, 0.0029966238317009168R}}}
            Case "BinomialLogit"
                Return New Reference With {.File = "glm_binomial_full.csv", .Beta = {-0.51367043964549497R, 1.2357599213449662R, -0.57427911396782683R}, .SE = {0.12422883439115234R, 0.15370917935957257R, 0.1231411482913502R},
                    .RawCovariance = New Double(,) {{0.015432803294184356R, -0.0040156685487611286R, 0.0023402120787755628R}, {-0.0040156685487611286R, 0.023626511819393251R, -0.0051578960264803903R}, {0.0023402120787755633R, -0.0051578960264803912R, 0.0151637424025123R}},
                    .ReportScale = 1R, .CoefficientScale = 1R, .LogLikelihood = -138.47047364210511R, .UnscaledLogLikelihood = -138.47047364210511R,
                    .Lower95 = {-0.75715448089354442R, 0.9344954657069966R, -0.81563132963377916R}, .Upper95 = {-0.27018639839744557R, 1.5370243769829357R, -0.3329268983018745R}, .Lower97 = {-0.78325823777628056R, 0.90219711027033844R, -0.84150653495959937R}, .Upper97 = {-0.24408264151470938R, 1.569322732419594R, -0.30705169297605434R},
                    .Samples = New Double(,) {{0.05291897883116016R, -2.8846226025456825R, -0.05291897883116016R, -0.3297594087792392R, -0.2363807796121207R, 0.011559081806947088R, -0.33168195002742856R, -0.2377589110224293R, 0.00022035604708742931R}, {0.50457571658074307R, 0.018303377295911749R, -0.50457571658074307R, -1.185192596438162R, -1.009193693390837R, 0.0098704393898566781R, -1.1910854420744548R, -1.0142114623763547R, 0.003418064342168332R}, {0.77381913408449121R, 1.2300031985183972R, 0.22618086591550879R, 0.71612444392372399R, 0.54064003068508293R, 0.0080969027740026636R, 0.71904136443903666R, 0.54284216749284797R, 0.00080181758205965354R}}}
            Case "BinomialProbit"
                Return New Reference With {.File = "glm_binomial_full.csv", .Beta = {-0.32077010588634447R, 0.72965448554518164R, -0.34485755495191145R}, .SE = {0.072844977176532544R, 0.085858522819885028R, 0.071560797982628724R},
                    .RawCovariance = New Double(,) {{0.0053063906998495466R, -0.00097024965411787484R, 0.00058635618463942095R}, {-0.00097024965411787484R, 0.0073716859408127179R, -0.0013696309986299029R}, {0.00058635618463942084R, -0.0013696309986299024R, 0.0051209478079105985R}},
                    .ReportScale = 1R, .CoefficientScale = 1R, .LogLikelihood = -138.49022428845836R, .UnscaledLogLikelihood = -138.49022428845836R,
                    .Lower95 = {-0.46354363760699047R, 0.56137487305239664R, -0.48511414170281031R}, .Upper95 = {-0.17799657416569847R, 0.89793409803796664R, -0.20460096820101262R}, .Lower97 = {-0.47885028991250467R, 0.54333373134012475R, -0.50015095406628662R}, .Upper97 = {-0.1626899218601843R, 0.91597523975023853R, -0.18956415583753625R},
                    .Samples = New Double(,) {{0.043185247757527835R, -1.7148621938959658R, -0.043185247757527835R, -0.29713793965433011R, -0.2124485525073759R, 0.01427107915073085R, -0.29928114606052192R, -0.21398090848739543R, 0.00022096735413790699R}, {0.50877336106521354R, 0.021993327833464804R, -0.50877336106521354R, -1.1923503438676339R, -1.0177034032480623R, 0.0089897675945499137R, -1.1977462282969846R, -1.0223089371630949R, 0.0031601913931281812R}, {0.76605061278347397R, 0.72590212383532515R, 0.23394938721652603R, 0.73007812909918524R, 0.55262715800487394R, 0.0081809131274506123R, 0.73308293111321277R, 0.55490162032773271R, 0.00084660348214057304R}}}
            Case "PoissonLog"
                Return New Reference With {.File = "glm_poisson_full.csv", .Beta = {0.24440700469112606R, 0.65651552870487773R, -0.21568037308800622R}, .SE = {0.048782401310324283R, 0.043759360024106422R, 0.041571971502115848R},
                    .RawCovariance = New Double(,) {{0.0023797226776015286R, -0.0011627072213782742R, 0.00044399733401182868R}, {-0.0011627072213782738R, 0.0019148815897193634R, -0.0002769578804379885R}, {0.00044399733401182862R, -0.0002769578804379885R, 0.0017282288145727322R}},
                    .ReportScale = 1R, .CoefficientScale = 1R, .LogLikelihood = -354.13580230074427R, .UnscaledLogLikelihood = -354.13580230074427R,
                    .Lower95 = {0.14879525504351093R, 0.57074875907110734R, -0.29715993999847878R}, .Upper95 = {0.34001875433874118R, 0.74228229833864812R, -0.13420080617753369R}, .Lower97 = {0.13854478501212289R, 0.56155376258730594R, -0.30589530842196738R}, .Upper97 = {0.3502692243701292R, 0.75147729482244952R, -0.12546543775404506R},
                    .Samples = New Double(,) {{0.40605673641123152R, -0.90126238428855709R, 0.59394326358876848R, 0.78398867428016916R, 0.93207659156628719R, 0.011046052918806665R, 0.78835486987437065R, 0.9372675194981116R, 0.0032706715309158241R}, {1.6353767664484085R, 0.49187321599715939R, 1.3646232335515915R, 0.95456166323738323R, 1.0670968782264363R, 0.0082411204400811185R, 0.95851947150496053R, 1.0715212805564305R, 0.0031802444995115971R}, {3.0342857004562225R, 1.1099760427606826R, 0.96571429954377752R, 0.52831614378713487R, 0.55439643247305914R, 0.008787392880976394R, 0.53065281581584078R, 0.55684845414948947R, 0.00091631755900164569R}}}
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(design))
        End Select
    End Function

    Friend Shared Function Data(file As String) As Double(,)
        Dim directory As New DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory)
        While directory IsNot Nothing
            Dim path = IO.Path.Combine(directory.FullName, "BESHStat.Core.Tests", "TestData", file)
            If IO.File.Exists(path) Then
                Dim lines = IO.File.ReadAllLines(path)
                Assert.AreEqual(251, lines.Length, "All250 original observations are required.")
                Assert.AreEqual("id,y,x1,x2", lines(0))
                Dim values(249, 2) As Double
                For i = 1 To 250
                    Dim cells = lines(i).Split(","c)
                    For j = 0 To 2 : values(i - 1, j) = Double.Parse(cells(j + 1), CultureInfo.InvariantCulture) : Next
                Next
                Return values
            End If
            directory = directory.Parent
        End While
        Throw New FileNotFoundException("Original independent GLM input is required: " & file)
    End Function

    Private Shared Function Fit(design As String, alpha As Double, Optional unitZero As Boolean = False,
                                Optional omitVectors As Boolean = False) As GLM
        Dim r = Expected(design), input = Data(r.File)
        Dim rows = Enumerable.Range(0, 250).Select(Function(i) 7 + 3 * i).ToArray()
        If Not design.StartsWith("Poisson", StringComparison.Ordinal) Then Array.Reverse(rows)
        Dim offset = Enumerable.Range(1, 250).Select(Function(i) If(unitZero, 0.0R, 0.03R * (i Mod 3))).ToArray()
        Dim weights = Enumerable.Range(1, 250).Select(Function(i) If(unitZero, 1.0R, 1.0R + (i Mod 2))).ToArray()
        Dim family As Family, link As Link
        Select Case design
            Case "GaussianIdentity" : family = New Gaussian() : link = New Identity()
            Case "GaussianLog" : family = New Gaussian() : link = New Log()
            Case "BinomialLogit" : family = New Binomial() : link = New Logit()
            Case "BinomialProbit" : family = New Binomial() : link = New Probit()
            Case "PoissonLog" : family = New Poisson() : link = New Log()
            Case Else : Throw New ArgumentOutOfRangeException(NameOf(design))
        End Select
        Dim model As New GLM(family, link) With {.bReturnCov = True, .bComputeResiduals = True}
        model.data(input, rows, If(omitVectors, Nothing, offset), If(omitVectors, Nothing, weights))
        model.setVarNames({"y", "x1", "x2"})
        model.settingInputs(alpha, 100, 0.000000000001R)
        model.Fit(1, False)
        Return model
    End Function

    Private Shared Sub Close(expectedValue As Double, actual As Double, absolute As Double,
                             relative As Double, message As String)
        Assert.IsFalse(Double.IsNaN(actual) OrElse Double.IsInfinity(actual), message)
        Assert.IsTrue(Math.Abs(expectedValue - actual) <= absolute + relative * Math.Abs(expectedValue),
                      message & ": expected=" & expectedValue.ToString("R", CultureInfo.InvariantCulture) & "; actual=" & actual.ToString("R", CultureInfo.InvariantCulture))
    End Sub

    <DataTestMethod>
    <DataRow("GaussianIdentity")><DataRow("GaussianLog")><DataRow("BinomialLogit")><DataRow("BinomialProbit")><DataRow("PoissonLog")>
    Public Sub WeightedMeanInferenceAndReportingMatchIndependentReference(design As String)
        Dim r = Expected(design), baseline As GLM = Nothing
        For Each alpha In {0.05R, 0.03R}
            Dim fit = PriorWeightedGlmReferenceTests.Fit(design, alpha)
            Assert.IsTrue(fit.Converged, design & " prospective stricter-control root")
            Assert.IsTrue(fit.HasReportData)
            Assert.AreEqual(247, fit.DFresid)
            Close(r.ReportScale, fit.ScaleSECoef, 0.0000001R, 0.00000002R, "descriptive unweighted reporting scale")
            If design = "PoissonLog" Then
                Assert.IsTrue(Double.IsNaN(fit.LogLikelihood))
                Assert.IsTrue(Double.IsNaN(fit.LogLikelihoodUnscaled))
                Assert.AreEqual("Log likelihood (descriptive unweighted row sum)", fit.results.ModelTableLabels(4))
                Close(r.LogLikelihood, CDbl(fit.results.ModelTableVals(4, 0)), 0.000000001R, 0.00000000001R, "labelled unweighted log sum")
            Else
                Close(r.LogLikelihood, fit.LogLikelihood, 0.000000001R, 0.00000000001R, "descriptive scaled likelihood")
                Close(r.UnscaledLogLikelihood, fit.LogLikelihoodUnscaled, 0.000000001R, 0.00000000001R, "unscaled likelihood")
            End If
            Dim covariance = fit.VarCovar, lower = If(alpha = 0.05R, r.Lower95, r.Lower97), upper = If(alpha = 0.05R, r.Upper95, r.Upper97)
            For j = 0 To 2
                Close(r.Beta(j), fit.results.Coeffs_est(j), 0.00000001R, 0.00000001R, "independent beta " & j)
                Close(r.SE(j), fit.results.Coeffs_SEs(j), 0.00000001R, 0.00000001R, "prior-weight inference SE " & j)
                Close(lower(j), fit.results.Coeffs_CIlowZ(j), 0.0000002R, 0.00000002R, "normal CI lower " & j)
                Close(upper(j), fit.results.Coeffs_CIhighZ(j), 0.0000002R, 0.00000002R, "normal CI upper " & j)
                Close(r.CoefficientScale, fit.results.Coeffs_SEs(j) ^ 2 / covariance(j, j), 0.00000001R, 0.00000001R, "coefficient scale is distinct from descriptive reporting scale")
                For k = 0 To 2
                    Close(r.RawCovariance(j, k), covariance(j, k), 0.00000001R, 0.00000001R, "raw inverse expected information " & j & "," & k)
                Next
                If baseline IsNot Nothing Then
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.results.Coeffs_est(j)), BitConverter.DoubleToInt64Bits(fit.results.Coeffs_est(j)), "alpha preserves beta bits")
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.results.Coeffs_SEs(j)), BitConverter.DoubleToInt64Bits(fit.results.Coeffs_SEs(j)), "alpha preserves SE bits")
                    Assert.AreEqual(BitConverter.DoubleToInt64Bits(baseline.results.Coeffs_PvaluesZ(j)), BitConverter.DoubleToInt64Bits(fit.results.Coeffs_PvaluesZ(j)), "alpha preserves p bits")
                    Assert.IsTrue(fit.results.Coeffs_CIlowZ(j) < baseline.results.Coeffs_CIlowZ(j))
                    Assert.IsTrue(fit.results.Coeffs_CIhighZ(j) > baseline.results.Coeffs_CIhighZ(j))
                End If
            Next
            Dim residual = fit.AllResiduals, sampleRows As Integer() = {0, 124, 249}
            Assert.AreEqual(251, residual.GetLength(0)) : Assert.AreEqual(7, residual.GetLength(1))
            For s = 0 To 2
                Dim row = sampleRows(s)
                Close(r.Samples(s, 0), fit.PredictedResponses(row), 0.0000001R, 0.00000002R, "fitted mean at physical row " & row)
                Close(r.Samples(s, 1), fit.LinPred(row), 0.0000001R, 0.00000002R, "linear predictor including offset " & row)
                For c = 0 To 6 : Close(r.Samples(s, c + 2), CDbl(residual(row + 1, c)), 0.0000001R, 0.00000002R, "residual column " & c & " at physical row " & row) : Next
            Next
            baseline = fit
        Next
        ' Omitted vectors and explicit zero/unit vectors are the same admitted equations.
        Dim omitted = Fit(design, 0.05R, True, True), explicitFit = Fit(design, 0.05R, True, False)
        Assert.IsTrue(omitted.Converged AndAlso explicitFit.Converged)
        CollectionAssert.AreEqual(omitted.PredictedResponses.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray(), explicitFit.PredictedResponses.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
        CollectionAssert.AreEqual(omitted.results.Coeffs_est.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray(), explicitFit.results.Coeffs_est.Select(Function(v) BitConverter.DoubleToInt64Bits(v)).ToArray())
    End Sub
End Class
