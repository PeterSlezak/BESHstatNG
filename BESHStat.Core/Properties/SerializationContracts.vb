Option Explicit On
Option Strict On

Imports System.Runtime.Serialization

' CLR ownership moves independently of the existing serialized contract namespaces.
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatCoreSmoke", ClrNamespace:="BESHStatNG.Core.BESHStatCoreSmoke")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG", ClrNamespace:="BESHStatNG.Core")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.Agreement", ClrNamespace:="BESHStatNG.Core.Agreement")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.AppInfrastructure", ClrNamespace:="BESHStatNG.Core.AppInfrastructure")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.CausalInference", ClrNamespace:="BESHStatNG.Core.CausalInference")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.DataManagement", ClrNamespace:="BESHStatNG.Core.DataManagement")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.Matrix", ClrNamespace:="BESHStatNG.Core.Matrix")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.Multivariate", ClrNamespace:="BESHStatNG.Core.Multivariate")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.Reporting", ClrNamespace:="BESHStatNG.Core.Reporting")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.Resampling", ClrNamespace:="BESHStatNG.Core.Resampling")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.SampleSizeCalc", ClrNamespace:="BESHStatNG.Core.SampleSizeCalc")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.StatisticalProcessControl", ClrNamespace:="BESHStatNG.Core.StatisticalProcessControl")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.WorksheetCompatibility", ClrNamespace:="BESHStatNG.Core.WorksheetCompatibility")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.assumptions", ClrNamespace:="BESHStatNG.Core.assumptions")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.contingencytable", ClrNamespace:="BESHStatNG.Core.contingencytable")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.distributions", ClrNamespace:="BESHStatNG.Core.distributions")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.equivalencetests", ClrNamespace:="BESHStatNG.Core.equivalencetests")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.nonparametric", ClrNamespace:="BESHStatNG.Core.nonparametric")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.parametric", ClrNamespace:="BESHStatNG.Core.parametric")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.regression", ClrNamespace:="BESHStatNG.Core.regression")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.survival", ClrNamespace:="BESHStatNG.Core.survival")>
