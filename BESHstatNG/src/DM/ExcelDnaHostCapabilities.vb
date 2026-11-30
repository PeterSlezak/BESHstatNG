Option Explicit On
Option Strict On

Imports BESHStatNG.Excel.Common

''' <summary>
''' Windows Excel-DNA host capability adapter. This reports only operations already
''' implemented by the existing COM import/output flows. It does not probe or open Excel.
''' </summary>
Public NotInheritable Class ExcelDnaHostCapabilities
    Private Sub New()
    End Sub

    ''' <summary>Validate output before the first shared output write.</summary>
    Public Shared Sub EnsureCanWrite(analysisId As String, target As SpreadsheetOutputTarget)
        HostCapabilityPreflight.CheckRunAndWrite(analysisId, Global.BESHStatNG.Excel.Common.HostCapabilityProfiles.WindowsExcelDna(), target, False).EnsureSupported()
    End Sub
End Class
