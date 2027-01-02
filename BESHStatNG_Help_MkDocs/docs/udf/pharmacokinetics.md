# Pharmacokinetics UDFs

_Generated from the current ExcelUDFs VB declarations and authored numerical documentation notes._
## Related dialog documentation

- [Pk Nca](../methods/pk-nca.md)

## BESH.PK.AUCi

**Function wizard:** Infinite exposure using measured Clast / Expozícia do nekonečna z nameranej Clast.

### Syntax

`=BESH.PK.AUCi(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.AUCi_pre

**Function wizard:** Infinite exposure using fitted Clast / Expozícia do nekonečna z odhadnutej Clast.

### Syntax

`=BESH.PK.AUCi_pre(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.AUCt

**Function wizard:** Observed exposure through Tlast / Pozorovaná expozícia do Tlast.

### Syntax

`=BESH.PK.AUCt(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.AUMCi

**Function wizard:** Infinite first moment using measured Clast / Prvý moment do nekonečna z nameranej Clast.

### Syntax

`=BESH.PK.AUMCi(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.AUMCi_pre

**Function wizard:** Infinite first moment using fitted Clast / Prvý moment do nekonečna z odhadnutej Clast.

### Syntax

`=BESH.PK.AUMCi_pre(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.AUMCt

**Function wizard:** Observed first moment through Tlast / Pozorovaný prvý moment do Tlast.

### Syntax

`=BESH.PK.AUMCt(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.CL

**Function wizard:** Clearance from measured tail, CL/F for EV / Klírens z nameraného chvosta, CL/F pri EV.

### Syntax

`=BESH.PK.CL(time, conc, dose, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **dose** — Required positive dose in mg. / Povinná kladná dávka v mg.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.CL_pre

**Function wizard:** Clearance from fitted tail, CL/F for EV / Klírens z odhadnutého chvosta, CL/F pri EV.

### Syntax

`=BESH.PK.CL_pre(time, conc, dose, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **dose** — Required positive dose in mg. / Povinná kladná dávka v mg.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Clast

**Function wizard:** Last quantifiable concentration / Posledná kvantifikovateľná koncentrácia.

### Syntax

`=BESH.PK.Clast(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Clast_pre

**Function wizard:** Fitted concentration at Tlast / Odhadnutá koncentrácia v čase Tlast.

### Syntax

`=BESH.PK.Clast_pre(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Cmax

**Function wizard:** Measured peak concentration / Nameraná maximálna koncentrácia.

### Syntax

`=BESH.PK.Cmax(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Lambdaz

**Function wizard:** Terminal elimination rate / Rýchlostná konštanta terminálnej eliminácie.

### Syntax

`=BESH.PK.Lambdaz(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.MRTi

**Function wizard:** Mean residence time from measured tail / Stredný čas zotrvania z nameraného chvosta.

### Syntax

`=BESH.PK.MRTi(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.MRTi_pre

**Function wizard:** Mean residence time from fitted tail / Stredný čas zotrvania z odhadnutého chvosta.

### Syntax

`=BESH.PK.MRTi_pre(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.MRTt

**Function wizard:** Observed AUMCt divided by AUCt / Pozorovaný pomer AUMCt a AUCt.

### Syntax

`=BESH.PK.MRTt(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.NCA

**Function wizard:** Evaluate one profile and return its handle / Vyhodnotí profil a vráti jeho identifikátor.

### Syntax

`=BESH.PK.NCA(time, conc, dose, route, timeUnit, concUnit, doseUnit, integration, terminalMask, infusionDuration, ivOrigin, suppliedC0, lloq, cutoff, partialStart, partialEnd)`

### Parameters

- **time** — Single column of elapsed times without a heading. / Stĺpec času od dávky bez hlavičky.
- **conc** — Aligned single column of measured concentrations without a heading. / Priradený stĺpec meranej koncentrácie bez hlavičky.
- **dose** — Required positive dose in the selected dose unit. / Povinná kladná dávka vo vybranej jednotke.
- **route** — Required EV, BOLUS or INFUSION. / Povinná hodnota EV, BOLUS alebo INFUSION.
- **timeUnit** — h (default), min, s or d. / h (predvolené), min, s alebo d.
- **concUnit** — mg/L (default), ug/mL, ng/mL, g/L or ug/L. / mg/L (predvolené), ug/mL, ng/mL, g/L alebo ug/L.
- **doseUnit** — mg (default), g or ug. / mg (predvolené), g alebo ug.
- **integration** — LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **terminalMask** — Omit or use AUTO. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **infusionDuration** — Positive duration in the selected time unit, required for INFUSION. / Kladné trvanie vo vybranej jednotke času, povinné pri INFUSION.
- **ivOrigin** — Bolus origin MEASURED (default), SUPPLIED, BACK-EXTRAPOLATE or FIRST-SAMPLE. / Počiatok bolusu MEASURED (predvolené), SUPPLIED, BACK-EXTRAPOLATE alebo FIRST-SAMPLE.
- **suppliedC0** — Positive concentration for SUPPLIED origin. / Kladná koncentrácia pre počiatok SUPPLIED.
- **lloq** — Lower limit of quantification in the selected concentration unit. / Dolná hranica kvantifikácie vo vybranej jednotke koncentrácie.
- **cutoff** — Optional cutoff in elapsed time units. / Voliteľná časová hranica od dávky.
- **partialStart** — Start of the optional partial interval in elapsed time units. / Začiatok voliteľného čiastkového intervalu od dávky.
- **partialEnd** — End of the optional partial interval in elapsed time units. / Koniec voliteľného čiastkového intervalu od dávky.

### Returns

An opaque handle for the current workbook session. Refer to its cell in BESH.PK.PARAMS. / Nepriehľadný identifikátor v aktuálnej relácii zošita. Na jeho bunku odkážte vo funkcii BESH.PK.PARAMS.

## BESH.PK.PARAMS

**Function wizard:** Spill endpoints for an NCA handle / Zobrazí výsledky pre identifikátor NCA.

### Syntax

`=BESH.PK.PARAMS(handle)`

### Parameters

- **handle** — Reference to a cell holding the current workbook's BESH.PK.NCA handle. / Odkaz na bunku s identifikátorom BESH.PK.NCA aktuálneho zošita.

### Returns

A table with Endpoint, Value, Unit, Status and Tail columns. Unavailable numbers have visually empty cells. / Tabuľka so stĺpcami Endpoint, Value, Unit, Status a Tail. Nedostupné hodnoty majú vizuálne prázdne bunky.

## BESH.PK.Thalf

**Function wizard:** Terminal half-life / Terminálny polčas.

### Syntax

`=BESH.PK.Thalf(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Tlast

**Function wizard:** Time of the last quantifiable sample / Čas poslednej kvantifikovateľnej vzorky.

### Syntax

`=BESH.PK.Tlast(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Tmax

**Function wizard:** Time of the measured peak / Čas nameraného maxima.

### Syntax

`=BESH.PK.Tmax(time, conc, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Vd

**Function wizard:** Terminal volume from measured tail, Vz/F for EV / Terminálny objem z nameraného chvosta, Vz/F pri EV.

### Syntax

`=BESH.PK.Vd(time, conc, dose, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **dose** — Required positive dose in mg. / Povinná kladná dávka v mg.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.

## BESH.PK.Vd_pre

**Function wizard:** Terminal volume from fitted tail, Vz/F for EV / Terminálny objem z odhadnutého chvosta, Vz/F pri EV.

### Syntax

`=BESH.PK.Vd_pre(time, conc, dose, route, integration, term, Tinf)`

### Parameters

- **time** — Single column of elapsed times in hours without a heading. / Stĺpec času od dávky v hodinách bez hlavičky.
- **conc** — Aligned single column of concentrations in mg/L without a heading. / Priradený stĺpec koncentrácie v mg/L bez hlavičky.
- **dose** — Required positive dose in mg. / Povinná kladná dávka v mg.
- **route** — Optional EV (default), BOLUS or INFUSION. / Voliteľné EV (predvolené), BOLUS alebo INFUSION.
- **integration** — Optional LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN. / Voliteľné LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN.
- **term** — Omit or use AUTO for automatic selection. For a manual fit use an aligned Boolean or 0/1 column. / Vynechajte alebo zadajte AUTO. Pri manuálnom výbere použite priradený stĺpec s logickými hodnotami alebo 0/1.
- **Tinf** — Positive infusion duration in hours, required for INFUSION. / Kladné trvanie infúzie v hodinách, povinné pri INFUSION.

### Returns

A full-precision numeric endpoint or a native Excel error. An unavailable endpoint returns #N/A. / Ukazovateľ v plnej presnosti alebo chyba Excelu. Nedostupný ukazovateľ vráti #N/A.
