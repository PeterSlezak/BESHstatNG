Option Strict On
Option Explicit On

Imports System
Imports System.IO
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class TestRepositoryFilesTests
    Private Const FixturePath As String = "evidence/04A46/fixtures/bindings-wave-a-v1.xml"

    Private Shared Sub WithTemporaryDirectory(action As Action(Of String))
        Dim temp = Path.Combine(Path.GetTempPath(), "BESHStatNG-TestRepositoryFiles-" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(temp)
        Try
            action(temp)
        Finally
            Directory.Delete(temp, True)
        End Try
    End Sub

    Private Shared Function MakeRepository(parent As String, name As String, includeFixture As Boolean) As String
        Dim root = Path.Combine(parent, name)
        Directory.CreateDirectory(Path.Combine(root, "BESHStatNG.Test/bin/Debug"))
        File.WriteAllText(Path.Combine(root, "BESHStatNG.sln"), "synthetic solution marker")
        File.WriteAllText(Path.Combine(root, "BESHStatNG.Test/BESHStatNG.Tests.vbproj"), "synthetic project marker")
        If includeFixture Then
            Dim fixture = Path.Combine(root, FixturePath)
            Directory.CreateDirectory(Path.GetDirectoryName(fixture))
            File.WriteAllText(fixture, "<bindings/>")
        End If
        Return root
    End Function

    Private Shared Function OutputDirectory(root As String) As String
        Return Path.Combine(root, "BESHStatNG.Test/bin/Debug")
    End Function

    <TestMethod>
    Public Sub FindsRepositoryFromTestOutputWhenOverrideIsAbsentOrBlank()
        WithTemporaryDirectory(
            Sub(temp)
                Dim root = MakeRepository(temp, "checkout", True)
                For Each configured As String In New String() {Nothing, "", "   "}
                    Assert.AreEqual(Path.GetFullPath(Path.Combine(root, FixturePath)),
                                    TestRepositoryFiles.RequiredFile(FixturePath, configured, OutputDirectory(root)))
                Next
            End Sub)
    End Sub

    <TestMethod>
    Public Sub FallsBackToAssemblyDirectoryWhenBaseDirectoryIsIsolated()
        WithTemporaryDirectory(
            Sub(temp)
                Dim root = MakeRepository(temp, "checkout", True)
                Dim isolated = Directory.CreateDirectory(Path.Combine(temp, "isolated")).FullName
                Assert.AreEqual(Path.GetFullPath(Path.Combine(root, FixturePath)),
                                TestRepositoryFiles.RequiredFile(FixturePath, Nothing, isolated, OutputDirectory(root)))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub ConfiguredRootTakesPrecedenceOverTestOutput()
        WithTemporaryDirectory(
            Sub(temp)
                Dim configured = MakeRepository(temp, "configured", True)
                Dim other = MakeRepository(temp, "other", True)
                Assert.AreEqual(Path.GetFullPath(Path.Combine(configured, FixturePath)),
                                TestRepositoryFiles.RequiredFile(FixturePath, configured, OutputDirectory(other)))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub InvalidConfiguredRootDoesNotSilentlyFallBack()
        WithTemporaryDirectory(
            Sub(temp)
                Dim root = MakeRepository(temp, "checkout", True)
                Dim invalid = Path.Combine(temp, "missing")
                Dim failure = Assert.ThrowsException(Of DirectoryNotFoundException)(
                    Sub() TestRepositoryFiles.RequiredFile(FixturePath, invalid, OutputDirectory(root)))
                StringAssert.Contains(failure.Message, "BESHSTAT_04A02_SOURCE_ROOT")
                StringAssert.Contains(failure.Message, invalid)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub MissingFileInConfiguredRootDoesNotSilentlyFallBack()
        WithTemporaryDirectory(
            Sub(temp)
                Dim configured = MakeRepository(temp, "configured", False)
                Dim other = MakeRepository(temp, "other", True)
                Dim failure = Assert.ThrowsException(Of FileNotFoundException)(
                    Sub() TestRepositoryFiles.RequiredFile(FixturePath, configured, OutputDirectory(other)))
                Assert.AreEqual(Path.GetFullPath(Path.Combine(configured, FixturePath)), failure.FileName)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub MissingFileInNearestRepositoryDoesNotSearchAnotherCheckout()
        WithTemporaryDirectory(
            Sub(temp)
                Dim outer = MakeRepository(temp, "outer", True)
                Dim inner = MakeRepository(outer, "inner", False)
                Dim failure = Assert.ThrowsException(Of FileNotFoundException)(
                    Sub() TestRepositoryFiles.RequiredFile(FixturePath, Nothing, OutputDirectory(inner), OutputDirectory(outer)))
                Assert.AreEqual(Path.GetFullPath(Path.Combine(inner, FixturePath)), failure.FileName)
            End Sub)
    End Sub

    <TestMethod>
    Public Sub SolutionMarkerAloneDoesNotIdentifyRepository()
        WithTemporaryDirectory(
            Sub(temp)
                Dim root = MakeRepository(temp, "checkout", True)
                Dim output = OutputDirectory(root)
                File.WriteAllText(Path.Combine(output, "BESHStatNG.sln"), "unrelated solution marker")
                Assert.AreEqual(Path.GetFullPath(Path.Combine(root, FixturePath)),
                                TestRepositoryFiles.RequiredFile(FixturePath, Nothing, output))
            End Sub)
    End Sub

    <TestMethod>
    Public Sub MissingRepositoryGivesActionableError()
        WithTemporaryDirectory(
            Sub(temp)
                Dim failure = Assert.ThrowsException(Of DirectoryNotFoundException)(
                    Sub() TestRepositoryFiles.RequiredFile(FixturePath, Nothing, temp))
                StringAssert.Contains(failure.Message, "BESHSTAT_04A02_SOURCE_ROOT")
            End Sub)
    End Sub
End Class
