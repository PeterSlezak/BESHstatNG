Option Strict On
Option Explicit On

Imports System
Imports System.IO

' Resolves source-backed test inputs without a machine-specific default path.
Friend NotInheritable Class TestRepositoryFiles
    Private Const SourceRootVariable As String = "BESHSTAT_04A02_SOURCE_ROOT"

    Private Sub New()
    End Sub

    Friend Shared Function RequiredFile(relativePath As String) As String
        Return RequiredFile(relativePath,
                            Environment.GetEnvironmentVariable(SourceRootVariable),
                            AppDomain.CurrentDomain.BaseDirectory,
                            Path.GetDirectoryName(GetType(TestRepositoryFiles).Assembly.Location))
    End Function

    ' Explicit inputs allow testing without changing process environment variables.
    Friend Shared Function RequiredFile(relativePath As String,
                                        configuredRoot As String,
                                        baseDirectory As String,
                                        Optional assemblyDirectory As String = Nothing) As String
        Dim root As String
        If Not String.IsNullOrWhiteSpace(configuredRoot) Then
            root = Path.GetFullPath(configuredRoot)
            If Not IsRepositoryRoot(root) Then
                Throw New DirectoryNotFoundException(SourceRootVariable &
                    " does not identify a BESHStatNG repository: " & root)
            End If
        Else
            root = FindRepositoryRoot(baseDirectory)
            If root Is Nothing Then root = FindRepositoryRoot(assemblyDirectory)
            If root Is Nothing Then
                Throw New DirectoryNotFoundException(
                    "BESHStatNG repository root could not be located. Set " &
                    SourceRootVariable & " to the repository root for isolated test execution.")
            End If
        End If

        ' Once the root is selected, do not look in another checkout for a missing file.
        Dim fullPath = Path.GetFullPath(Path.Combine(root, relativePath))
        If Not File.Exists(fullPath) Then
            Throw New FileNotFoundException("Required BESHStatNG test input is missing: " & fullPath, fullPath)
        End If
        Return fullPath
    End Function

    Private Shared Function FindRepositoryRoot(startDirectory As String) As String
        If String.IsNullOrWhiteSpace(startDirectory) Then Return Nothing
        Dim folder As New DirectoryInfo(startDirectory)
        While folder IsNot Nothing
            If IsRepositoryRoot(folder.FullName) Then Return folder.FullName
            folder = folder.Parent
        End While
        Return Nothing
    End Function

    Private Shared Function IsRepositoryRoot(folder As String) As Boolean
        Return File.Exists(Path.Combine(folder, "BESHStatNG.sln")) AndAlso
               File.Exists(Path.Combine(folder, "BESHStatNG.Test/BESHStatNG.Tests.vbproj"))
    End Function
End Class
