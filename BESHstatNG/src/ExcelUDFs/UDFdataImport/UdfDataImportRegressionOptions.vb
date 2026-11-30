Option Explicit On
Option Strict On
Imports BESHStatNG.Core.regression
Imports BESHStatNG.Excel.Common

Imports System
Imports System.Collections.Generic

' Regression option and response-shape import helpers for worksheet UDFs.
' Keeps family/link/reference parsing and categorical-response validation behind the shared UdfDataImport facade.
Partial Friend Module UdfDataImport

    ''' <summary>
    ''' Parses the GLM/GEE family argument into the canonical display code expected by the model layer.
    ''' </summary>
    Friend Function GetRegressionFamilyCode(arg As Object) As String
        Return Global.BESHStatNG.Excel.Common.UdfDataImportOptions38.GetRegressionFamilyCode(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg))
    End Function

    ''' <summary>
    ''' Parses a GLM/GEE link argument into the canonical link name expected by the model layer.
    ''' </summary>
    Friend Function GetRegressionLinkName(arg As Object, familyDisplayName As String) As String
        Return Global.BESHStatNG.Excel.Common.UdfDataImportOptions38.GetRegressionLinkName(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg), familyDisplayName)
    End Function

    ''' <summary>
    ''' Parses the reference-category option supplied to multinomial/ordinal logit fit functions.
    ''' </summary>
    Friend Function GetReferenceCategory(arg As Object) As Global.BESHStatNG.Core.regression.ReferenceCategory
        Return Global.BESHStatNG.Excel.Common.UdfW2CompletionPreparation38.GetReferenceCategory(Global.BESHStatNG.WorksheetFunctions.ExcelArgReaders.AsString(arg))
    End Function

End Module