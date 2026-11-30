Option Explicit On
Option Strict On

Imports System.Runtime.Serialization

' CLR ownership moves independently of the existing serialized contract namespaces.
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon", ClrNamespace:="BESHStatNG.Excel.Common")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34", ClrNamespace:="BESHStatNG.Excel.Common.Chart34")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34.AgreementSeries", ClrNamespace:="BESHStatNG.Excel.Common.Chart34.AgreementSeries")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34.CdfSeries", ClrNamespace:="BESHStatNG.Excel.Common.Chart34.CdfSeries")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34.ComparisonSeries", ClrNamespace:="BESHStatNG.Excel.Common.Chart34.ComparisonSeries")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34.DumbbellSeries", ClrNamespace:="BESHStatNG.Excel.Common.Chart34.DumbbellSeries")>
<Assembly: ContractNamespace("http://schemas.datacontract.org/2004/07/BESHStatNG.ExcelCommon.Chart34.LadderSeries", ClrNamespace:="BESHStatNG.Excel.Common.Chart34.LadderSeries")>
