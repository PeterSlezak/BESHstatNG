Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports BESHStatNG.Core
Imports BESHStatNG.Excel.Common
Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class PortableNamespaceOwnershipTests
    <TestMethod>
    Public Sub PortableAssembliesOwnTheirSeparatedRootTypes()
        Assert.AreEqual("BESHStat.Core", GetType(CoreDataTable).Assembly.GetName().Name)
        Assert.AreEqual("BESHStatNG.Core.CoreDataTable", GetType(CoreDataTable).FullName)
        Assert.AreEqual("BESHStat.Excel.Common", GetType(GeneratedMethodMetadata).Assembly.GetName().Name)
        Assert.AreEqual("BESHStatNG.Excel.Common.GeneratedMethodMetadata", GetType(GeneratedMethodMetadata).FullName)
    End Sub

    <TestMethod>
    Public Sub PortableReflectionResolvesOnlyTheNewManagedIdentities()
        Dim core = GetType(CoreDataTable).Assembly
        Dim common = GetType(GeneratedMethodMetadata).Assembly
        Assert.IsNull(core.GetType("BESHStatNG.CoreDataTable", False))
        Assert.IsNull(common.GetType("BESHStatNG.ExcelCommon.GeneratedMethodMetadata", False))
        Assert.IsNotNull(core.GetType("BESHStatNG.Core.Matrix.MatrixArithmeticCore", True))
        Assert.IsNotNull(core.GetType("BESHStatNG.Core.AppInfrastructure.BeshStatNgSettings", True))
        Assert.IsNotNull(common.GetType("BESHStatNG.Excel.Common.ChartPreparation.CdfChartPreparation", True))
    End Sub

    <TestMethod>
    Public Sub PortableTypesHaveNoDuplicatedRootSegments()
        For Each assembly In {GetType(CoreDataTable).Assembly, GetType(GeneratedMethodMetadata).Assembly}
            For Each kind In assembly.GetTypes()
                Assert.IsFalse(kind.FullName.Contains(".Common.ExcelCommon"), kind.FullName)
                Assert.IsFalse(kind.FullName.Contains(".Core.BESHStatNG"), kind.FullName)
                Assert.IsFalse(kind.FullName.Contains(".Common.BESHStatNG"), kind.FullName)
            Next
        Next
    End Sub
End Class
