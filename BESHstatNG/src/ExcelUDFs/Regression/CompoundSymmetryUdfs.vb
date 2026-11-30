Option Explicit On
Option Strict On
Imports BESHStatNG.Core
Imports System
Imports ExcelDna.Integration
Imports BESHStatNG.Excel.Common

Namespace WorksheetFunctions
    ''' <summary>Opt-in explicit-input residual-CS REML report for the bounded three-visit, six-column design.</summary>
    ''' <remarks>Supply intercept, binary treatment, visit-2, visit-3, treatment-by-visit-2 and treatment-by-visit-3 columns.
    ''' Subject and source-row identifiers must be finite exact Int32 values. This route refits its own input and does not use a fitted handle.</remarks>
    Public Module CompoundSymmetryUdfs
        <ExcelFunction(Name:="BESH.REGR.MMRM_CS_INFERENCE_V1",
                       Category:="BESHStatNG - Regression",
                       Description:="Opt-in explicit-input residual-CS REML report with approximate expected-affine Kenward-Roger inference.")>
        Public Function MMRM_CS_INFERENCE_V1(response As Double(), fixedDesign As Double(,),
                                             subjectIds As Double(), visits As Double(), sourceRowIds As Double(),
                                             Optional alpha As Double = 0.05R) As Object
            If response Is Nothing OrElse subjectIds Is Nothing OrElse sourceRowIds Is Nothing OrElse
               subjectIds.Length <> response.Length OrElse sourceRowIds.Length <> response.Length Then
                Return Unavailable("Response, numeric subject IDs and explicit source-row IDs must have equal lengths.")
            End If
            Dim subjects(response.Length - 1) As Integer, rows(response.Length - 1) As Integer
            For i As Integer = 0 To response.Length - 1
                If Not IntegerId(subjectIds(i), subjects(i)) OrElse Not IntegerId(sourceRowIds(i), rows(i)) Then
                    Return Unavailable("Subject and source-row IDs must be finite exact Int32 values.")
                End If
            Next
            Dim names As String() = {"Intercept", "treatment_active", "visit2", "visit3", "treatment_active:visit2", "treatment_active:visit3"}
            Dim outcome = CompoundSymmetryInputReport.Build(response, fixedDesign, subjects, visits, rows, names, alpha)
            Return outcome.Report.ToOutputModel().Values
        End Function

        Private Function IntegerId(value As Double, ByRef result As Integer) As Boolean
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) OrElse value < Integer.MinValue OrElse
               value > Integer.MaxValue OrElse value <> Math.Truncate(value) Then Return False
            result = CInt(value)
            Return True
        End Function

        Private Function Unavailable(reason As String) As Object(,)
            Return New Object(,) {{"CS inference status", "Value"}, {"Availability", "Unavailable"},
                {"Reason", reason}, {"Policy", "Explicit bounded CS report; no partial inference or default substitution."}}
        End Function
    End Module
End Namespace
