Option Explicit On
Option Strict On

Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public NotInheritable Class PsmWorksheetDiagnosticTextTests
    <TestMethod>
    Public Sub PsmKnownWorksheetFitWarningsAreTranslatedWithoutChangingEnglishReport()
        Const warning As String = "Optimal pair matching found no eligible pairs. Check common support, exact groups, and caliper settings."
        Assert.AreEqual(warning, PsmWorksheetDiagnosticText.ForCulture(warning, "en"))
        Assert.AreEqual("Optimálne párovanie nenašlo žiadne prípustné páry. Skontrolujte spoločnú podporu, presné skupiny a toleranciu vzdialenosti.",
                        PsmWorksheetDiagnosticText.ForCulture(warning, "sk"))
        Assert.AreEqual("Diagnostiku prekrytia sa nepodarilo vypočítať.",
                        PsmWorksheetDiagnosticText.ForCulture("Overlap diagnostics could not be computed: nonfinite score", "sk"))
        Assert.AreEqual("Author-supplied label", PsmWorksheetDiagnosticText.ForCulture("Author-supplied label", "sk"))
    End Sub
End Class
