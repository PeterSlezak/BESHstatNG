Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports BESHStatNG.AppInfrastructure
Imports BESHStatNG.Excel.Common
Imports ExcelDna.Integration
Imports InteropExcel = Microsoft.Office.Interop.Excel

Namespace WorksheetFunctions
    Public Module NcaWorksheetUdfs
        Private Const Help As String = HelpLinks.FallbackBaseUrl & "/udf/pharmacokinetics/"
        Private Const Times As String = "Aligned elapsed time column, no heading / Stĺpec času od dávky bez hlavičky."
        Private Const Concentrations As String = "Aligned concentration column, no heading / Stĺpec koncentrácie bez hlavičky."
        Private Const DoseAmount As String = "Positive dose / Kladná dávka."
        Private Const RouteOption As String = "EV, BOLUS or INFUSION / EV, BOLUS alebo INFUSION."
        Private Const IntegrationOption As String = "LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN / Spôsob integrácie."
        Private Const TerminalOption As String = "Automatic or aligned TRUE/FALSE or 0/1 column / Automaticky alebo stĺpec 0/1 či TRUE/FALSE."
        Private Const DurationOption As String = "Positive infusion duration in time units / Kladné trvanie infúzie v jednotkách času."

        Private _host As New WindowsNcaFormulaHost(New WindowsNcaFormulaScope(), AddressOf ReadCaller, AddressOf ReadReference)
        Private _lifecycle As WindowsNcaFormulaLifecycle
        <ThreadStatic>
        Private _testHost As WindowsNcaFormulaHost

        Friend Sub Start(app As InteropExcel.Application)
            _lifecycle?.Close()
            _host = New WindowsNcaFormulaHost(New WindowsNcaFormulaScope(), AddressOf ReadCaller, AddressOf ReadReference)
            _lifecycle = New WindowsNcaFormulaLifecycle(app, _host.Scope)
        End Sub

        Friend Sub StopSession()
            _lifecycle?.Close()
            _lifecycle = Nothing
            _host.Scope.EndSession()
        End Sub

        Friend Sub WithTestHost(host As WindowsNcaFormulaHost, execute As Action)
            Dim previous = _testHost
            _testHost = host
            Try
                execute()
            Finally
                _testHost = previous
            End Try
        End Sub

        Private Function Calculate(id As String, ParamArray arguments As Object()) As Object
            Return If(_testHost, _host).Invoke(id, arguments)
        End Function

        Private Function ReadCaller() As Tuple(Of ExcelReference, String)
            Dim raw As Object = Nothing
            If XlCall.TryExcel(XlCall.xlfCaller, raw) <> XlCall.XlReturn.XlReturnSuccess Then Return Nothing
            Dim caller = TryCast(raw, ExcelReference)
            If caller Is Nothing OrElse caller.SheetId = IntPtr.Zero Then Return Nothing
            Dim name As Object = Nothing
            If XlCall.TryExcel(XlCall.xlSheetNm, name, caller) <> XlCall.XlReturn.XlReturnSuccess Then Return Nothing
            Return Tuple.Create(caller, TryCast(name, String))
        End Function

        Private Function ReadReference(reference As ExcelReference) As Object
            Return reference.GetValue()
        End Function

        <ExcelFunction(Name:="BESH.PK.Cmax", Category:="BESHStatNG - Pharmacokinetics", Description:="Measured peak concentration / Nameraná maximálna koncentrácia.", HelpTopic:=Help)>
        Public Function PKCmax(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKCMAX", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Tmax", Category:="BESHStatNG - Pharmacokinetics", Description:="Time of the measured peak / Čas nameraného maxima.", HelpTopic:=Help)>
        Public Function PKTmax(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKTMAX", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Clast", Category:="BESHStatNG - Pharmacokinetics", Description:="Last quantifiable concentration / Posledná kvantifikovateľná koncentrácia.", HelpTopic:=Help)>
        Public Function PKClast(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKCLAST", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Tlast", Category:="BESHStatNG - Pharmacokinetics", Description:="Time of the last quantifiable sample / Čas poslednej kvantifikovateľnej vzorky.", HelpTopic:=Help)>
        Public Function PKTlast(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKTLAST", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUCt", Category:="BESHStatNG - Pharmacokinetics", Description:="Observed exposure through Tlast / Pozorovaná expozícia do Tlast.", HelpTopic:=Help)>
        Public Function PKAUCt(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUCT", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUMCt", Category:="BESHStatNG - Pharmacokinetics", Description:="Observed first moment through Tlast / Pozorovaný prvý moment do Tlast.", HelpTopic:=Help)>
        Public Function PKAUMCt(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUMCT", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.MRTt", Category:="BESHStatNG - Pharmacokinetics", Description:="Observed AUMCt divided by AUCt / Pozorovaný pomer AUMCt a AUCt.", HelpTopic:=Help)>
        Public Function PKMRTt(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKMRTT", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Lambdaz", Category:="BESHStatNG - Pharmacokinetics", Description:="Terminal elimination rate / Rýchlostná konštanta terminálnej eliminácie.", HelpTopic:=Help)>
        Public Function PKLambdaz(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKLAMBDAZ", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Thalf", Category:="BESHStatNG - Pharmacokinetics", Description:="Terminal half-life / Terminálny polčas.", HelpTopic:=Help)>
        Public Function PKThalf(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKTHALF", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUCi", Category:="BESHStatNG - Pharmacokinetics", Description:="Infinite exposure using measured Clast / Expozícia do nekonečna z nameranej Clast.", HelpTopic:=Help)>
        Public Function PKAUCi(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUCI", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUMCi", Category:="BESHStatNG - Pharmacokinetics", Description:="Infinite first moment using measured Clast / Prvý moment do nekonečna z nameranej Clast.", HelpTopic:=Help)>
        Public Function PKAUMCi(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUMCI", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.MRTi", Category:="BESHStatNG - Pharmacokinetics", Description:="Mean residence time from measured tail / Stredný čas zotrvania z nameraného chvosta.", HelpTopic:=Help)>
        Public Function PKMRTi(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKMRTI", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.CL", Category:="BESHStatNG - Pharmacokinetics", Description:="Clearance from measured tail, CL/F for EV / Klírens z nameraného chvosta, CL/F pri EV.", HelpTopic:=Help)>
        Public Function PKCL(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="dose", Description:=DoseAmount)> dose As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKCL", time, conc, dose, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Vd", Category:="BESHStatNG - Pharmacokinetics", Description:="Terminal volume from measured tail, Vz/F for EV / Terminálny objem z nameraného chvosta, Vz/F pri EV.", HelpTopic:=Help)>
        Public Function PKVd(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="dose", Description:=DoseAmount)> dose As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKVD", time, conc, dose, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Clast_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Fitted concentration at Tlast / Odhadnutá koncentrácia v čase Tlast.", HelpTopic:=Help)>
        Public Function PKClast_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKCLAST_PRE", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUCi_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Infinite exposure using fitted Clast / Expozícia do nekonečna z odhadnutej Clast.", HelpTopic:=Help)>
        Public Function PKAUCi_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUCI_PRE", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.AUMCi_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Infinite first moment using fitted Clast / Prvý moment do nekonečna z odhadnutej Clast.", HelpTopic:=Help)>
        Public Function PKAUMCi_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKAUMCI_PRE", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.MRTi_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Mean residence time from fitted tail / Stredný čas zotrvania z odhadnutého chvosta.", HelpTopic:=Help)>
        Public Function PKMRTi_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKMRTI_PRE", time, conc, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.CL_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Clearance from fitted tail, CL/F for EV / Klírens z odhadnutého chvosta, CL/F pri EV.", HelpTopic:=Help)>
        Public Function PKCL_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="dose", Description:=DoseAmount)> dose As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKCL_PRE", time, conc, dose, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.Vd_pre", Category:="BESHStatNG - Pharmacokinetics", Description:="Terminal volume from fitted tail, Vz/F for EV / Terminálny objem z odhadnutého chvosta, Vz/F pri EV.", HelpTopic:=Help)>
        Public Function PKVd_pre(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="dose", Description:=DoseAmount)> dose As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> Optional route As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="term", Description:=TerminalOption)> Optional term As Object = Nothing,
            <ExcelArgument(Name:="Tinf", Description:=DurationOption)> Optional Tinf As Object = Nothing) As Object
            Return Calculate("PKVD_PRE", time, conc, dose, route, integration, term, Tinf)
        End Function

        <ExcelFunction(Name:="BESH.PK.NCA", Category:="BESHStatNG - Pharmacokinetics", Description:="Evaluate one profile and return its handle / Vyhodnotí profil a vráti jeho identifikátor.", HelpTopic:=Help)>
        Public Function PKNCA(
            <ExcelArgument(AllowReference:=True, Name:="time", Description:=Times)> time As Object,
            <ExcelArgument(AllowReference:=True, Name:="conc", Description:=Concentrations)> conc As Object,
            <ExcelArgument(Name:="dose", Description:=DoseAmount)> dose As Object,
            <ExcelArgument(Name:="route", Description:=RouteOption)> route As Object,
            <ExcelArgument(Name:="timeUnit", Description:="h, min, s or d / Jednotka času.")> Optional timeUnit As Object = Nothing,
            <ExcelArgument(Name:="concUnit", Description:="mg/L, ug/mL, ng/mL, g/L or ug/L / Jednotka koncentrácie.")> Optional concUnit As Object = Nothing,
            <ExcelArgument(Name:="doseUnit", Description:="mg, g or ug / Jednotka dávky.")> Optional doseUnit As Object = Nothing,
            <ExcelArgument(Name:="integration", Description:=IntegrationOption)> Optional integration As Object = Nothing,
            <ExcelArgument(AllowReference:=True, Name:="terminalMask", Description:=TerminalOption)> Optional terminalMask As Object = Nothing,
            <ExcelArgument(Name:="infusionDuration", Description:=DurationOption)> Optional infusionDuration As Object = Nothing,
            <ExcelArgument(Name:="ivOrigin", Description:="Bolus origin policy / Pravidlo pre začiatok IV bolusu.")> Optional ivOrigin As Object = Nothing,
            <ExcelArgument(Name:="suppliedC0", Description:="Supplied concentration at zero / Zadaná koncentrácia v čase nula.")> Optional suppliedC0 As Object = Nothing,
            <ExcelArgument(Name:="lloq", Description:="Lower quantification limit / Dolná hranica kvantifikácie.")> Optional lloq As Object = Nothing,
            <ExcelArgument(Name:="cutoff", Description:="Observed integration cutoff / Hranica pozorovanej integrácie.")> Optional cutoff As Object = Nothing,
            <ExcelArgument(Name:="partialStart", Description:="Start of partial exposure interval / Začiatok čiastkového intervalu.")> Optional partialStart As Object = Nothing,
            <ExcelArgument(Name:="partialEnd", Description:="End of partial exposure interval / Koniec čiastkového intervalu.")> Optional partialEnd As Object = Nothing) As Object
            Return Calculate("PKNCA", time, conc, dose, route, timeUnit, concUnit, doseUnit, integration, terminalMask, infusionDuration, ivOrigin, suppliedC0, lloq, cutoff, partialStart, partialEnd)
        End Function

        <ExcelFunction(Name:="BESH.PK.PARAMS", Category:="BESHStatNG - Pharmacokinetics", Description:="Spill endpoints for an NCA handle / Zobrazí výsledky pre identifikátor NCA.", HelpTopic:=Help)>
        Public Function PKPARAMS(
            <ExcelArgument(Name:="handle", Description:="Handle from NCA in this workbook / Identifikátor z NCA v tomto zošite.")> handle As Object) As Object
            Return Calculate("PKPARAMS", handle)
        End Function
    End Module
End Namespace

Namespace AppInfrastructure
    Friend NotInheritable Class WindowsNcaFormulaHost
        Private ReadOnly _caller As Func(Of Tuple(Of ExcelReference, String))
        Private ReadOnly _read As Func(Of ExcelReference, Object)
        Private ReadOnly _limits As Func(Of Tuple(Of Long, Long))

        Friend Sub New(scope As WindowsNcaFormulaScope, caller As Func(Of Tuple(Of ExcelReference, String)),
                       read As Func(Of ExcelReference, Object), Optional limits As Func(Of Tuple(Of Long, Long)) = Nothing)
            Me.Scope = scope
            _caller = caller
            _read = read
            _limits = If(limits, AddressOf CurrentLimits)
        End Sub

        Friend ReadOnly Property Scope As WindowsNcaFormulaScope

        Private Shared Function CurrentLimits() As Tuple(Of Long, Long)
            Dim settings = AppGlobals.GetCurrentSettings()
            Return Tuple.Create(settings.WorksheetInputCells.GetValueOrDefault(Long.MaxValue),
                                settings.WorksheetOutputCells.GetValueOrDefault(Long.MaxValue))
        End Function

        Friend Function Invoke(id As String, raw As Object()) As Object
            Dim caller As Tuple(Of ExcelReference, String) = Nothing
            Dim limits As Tuple(Of Long, Long) = Nothing
            Dim sourceIdentity As String = Nothing
            Dim arguments As Object()
            Try
                If id = "PKNCA" OrElse id = "PKPARAMS" Then caller = _caller()
                limits = _limits()
                arguments = Prepare(raw, limits.Item1, sourceIdentity)
            Catch ex As SpreadsheetInputValidationException
                arguments = {New SpreadsheetExcelErrorValue("#NUM!")}
            Catch ex As ArgumentException
                arguments = {New SpreadsheetExcelErrorValue("#VALUE!")}
            Catch ex As XlCallException
                arguments = {New SpreadsheetExcelErrorValue("#VALUE!")}
            End Try
            Dim maxInput = If(limits?.Item1, Long.MaxValue)
            Dim maxOutput = If(limits?.Item2, Long.MaxValue)
            Return ToExcel(Scope.Invoke(id, arguments, caller?.Item1, caller?.Item2, maxInput, maxOutput, sourceIdentity))
        End Function

        Private Function Prepare(raw As Object(), maxInput As Long, ByRef sourceIdentity As String) As Object()
            Dim cells As Long = 0
            Dim references As New List(Of String)
            For index = 0 To raw.Length - 1
                Dim reference = TryCast(raw(index), ExcelReference)
                If reference IsNot Nothing Then
                    If reference.InnerReferences.Count <> 1 OrElse reference.ColumnFirst <> reference.ColumnLast Then
                        Throw New ArgumentException("Expected one contiguous column.")
                    End If
                    cells += CLng(reference.RowLast) - reference.RowFirst + 1
                    references.Add(String.Format(CultureInfo.InvariantCulture, "{0}:{1}:{2}:{3}:{4}",
                        index, reference.SheetId.ToInt64(), reference.RowFirst, reference.RowLast, reference.ColumnFirst))
                Else
                    Dim matrix = TryCast(raw(index), Array)
                    If matrix Is Nothing Then
                        If raw(index) IsNot Nothing AndAlso Not TypeOf raw(index) Is ExcelMissing Then cells += 1
                        Continue For
                    End If
                    If matrix.Rank <> 2 OrElse matrix.GetLength(1) <> 1 Then Throw New ArgumentException("Expected one array column.")
                    If matrix.GetLength(0) > SpreadsheetRangeAddress.ExcelMaxRows Then Throw New SpreadsheetInputValidationException(New SpreadsheetValidationReport({
                        New SpreadsheetValidationIssue("input.udf-response", SpreadsheetValidationSeverity.Error, "Array exceeds the Excel row limit.", "maxInputCells")
                    }))
                    cells += matrix.LongLength
                End If
            Next
            Dim safety = WindowsNcaSource.SafetyLimits
            Dim budget As New InputAcquisitionBudget(New InputSizeLimits(maxRangeCells:=Long.MaxValue, maxTotalCells:=maxInput,
                maxEstimatedBytes:=safety.MaxEstimatedBytes, estimatedBytesPerCell:=safety.EstimatedBytesPerCell,
                timeBudgetMilliseconds:=safety.TimeBudgetMilliseconds))
            If cells > 0 Then budget.AddRange(cells, 1)
            sourceIdentity = If(references.Count = 0, Nothing, String.Join(";", references))
            Dim arguments(raw.Length - 1) As Object
            For index = 0 To arguments.Length - 1
                Dim value = raw(index)
                Dim reference = TryCast(value, ExcelReference)
                budget.Checkpoint()
                If reference IsNot Nothing Then value = WindowsSpreadsheetTransport.ReadUdfMatrix(reference, _read)
                Dim matrix = TryCast(value, Array)
                If matrix Is Nothing Then
                    arguments(index) = ToCommon(value, inMatrix:=False)
                    Continue For
                End If
                Dim column(matrix.GetLength(0) - 1, 0) As Object
                For row = 0 To column.GetLength(0) - 1
                    If row Mod safety.MaxChunkCells = 0 Then budget.Checkpoint()
                    column(row, 0) = ToCommon(matrix.GetValue(row + matrix.GetLowerBound(0), matrix.GetLowerBound(1)), inMatrix:=True)
                Next
                arguments(index) = column
            Next
            budget.Checkpoint()
            Return arguments
        End Function

        Private Shared Function ToCommon(value As Object, inMatrix As Boolean) As Object
            If TypeOf value Is ExcelMissing Then Return Nothing
            If TypeOf value Is ExcelEmpty Then Return If(inMatrix, Nothing, SpreadsheetCellValue.BlankCell())
            If TypeOf value Is ExcelError Then
                Return New SpreadsheetExcelErrorValue(String.Empty, CInt(DirectCast(value, ExcelError)).ToString(CultureInfo.InvariantCulture))
            End If
            Return value
        End Function

        Private Shared Function ToExcel(value As Object) As Object
            Dim errorValue = TryCast(value, SpreadsheetExcelErrorValue)
            If errorValue IsNot Nothing Then
                Dim code As Integer
                If Integer.TryParse(errorValue.NativeCode, NumberStyles.None, CultureInfo.InvariantCulture, code) Then
                    Return CType(code, ExcelError)
                End If
                Select Case errorValue.Code
                    Case "#NUM!" : Return ExcelError.ExcelErrorNum
                    Case "#N/A" : Return ExcelError.ExcelErrorNA
                    Case Else : Return ExcelError.ExcelErrorValue
                End Select
            End If
            Dim spill = TryCast(value, Object(,))
            If spill Is Nothing Then Return value
            For row = 0 To spill.GetLength(0) - 1
                For column = 0 To spill.GetLength(1) - 1
                    ' Excel-DNA marshals a null or ExcelEmpty output as numeric zero.
                    If spill(row, column) Is Nothing Then spill(row, column) = String.Empty
                Next
            Next
            Return spill
        End Function
    End Class
End Namespace
