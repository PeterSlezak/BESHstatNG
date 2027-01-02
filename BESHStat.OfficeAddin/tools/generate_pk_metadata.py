"""Generate bilingual Office Custom Functions metadata for module 400."""
import argparse
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "wwwroot"
HELP = "https://www.beshstat.eu/beshstatng/help/latest/methods/"
ENDPOINTS = [
    ("Cmax", "Measured peak concentration.", "Najvyššia nameraná koncentrácia."),
    ("Tmax", "Time of the earliest measured peak.", "Čas prvého nameraného maxima."),
    ("Clast", "Last quantifiable measured concentration.", "Posledná kvantifikovateľná nameraná koncentrácia."),
    ("Tlast", "Time of the last quantifiable sample.", "Čas poslednej kvantifikovateľnej vzorky."),
    ("AUCt", "Observed exposure through Tlast.", "Pozorovaná expozícia do Tlast."),
    ("AUMCt", "Observed first moment through Tlast.", "Pozorovaný prvý moment do Tlast."),
    ("MRTt", "Ratio of observed first moment to observed exposure.", "Pomer pozorovaného prvého momentu a expozície."),
    ("Lambdaz", "Qualified terminal elimination rate constant.", "Kvalifikovaná terminálna eliminačná konštanta."),
    ("Thalf", "Terminal half-life.", "Terminálny polčas."),
    ("AUCi", "Exposure to infinity using measured Clast.", "Expozícia do nekonečna z nameranej Clast."),
    ("AUMCi", "First moment to infinity using measured Clast.", "Prvý moment do nekonečna z nameranej Clast."),
    ("MRTi", "Mean residence time from measured Clast, adjusted for infusion.", "Stredný čas zotrvania z nameranej Clast s korekciou pre infúziu."),
    ("CL", "Clearance from measured Clast, apparent (CL/F) for EV.", "Klírens z nameranej Clast, pri EV zdanlivý (CL/F)."),
    ("Vd", "Terminal volume from measured Clast, apparent (Vz/F) for EV.", "Terminálny distribučný objem z nameranej Clast, pri EV zdanlivý (Vz/F)."),
    ("Clast_pre", "Fitted concentration at the same Tlast.", "Odhadnutá koncentrácia v tom istom čase Tlast."),
    ("AUCi_pre", "Exposure to infinity using fitted Clast.", "Expozícia do nekonečna z odhadnutej Clast."),
    ("AUMCi_pre", "First moment to infinity using fitted Clast.", "Prvý moment do nekonečna z odhadnutej Clast."),
    ("MRTi_pre", "Mean residence time from fitted Clast, adjusted for infusion.", "Stredný čas zotrvania z odhadnutej Clast s korekciou pre infúziu."),
    ("CL_pre", "Clearance from fitted Clast, apparent (CL/F) for EV.", "Klírens z odhadnutej Clast, pri EV zdanlivý (CL/F)."),
    ("Vd_pre", "Terminal volume from fitted Clast, apparent (Vz/F) for EV.", "Terminálny distribučný objem z odhadnutej Clast, pri EV zdanlivý (Vz/F)."),
]
PARAMETER_HELP = {
    "time": ("One column of dose-relative times without a heading.", "Jeden stĺpec časov od dávky bez hlavičky."),
    "conc": ("One aligned column of concentrations without a heading.", "Jeden zarovnaný stĺpec koncentrácií bez hlavičky."),
    "dose": ("Positive dose (mg by default).", "Kladná dávka (predvolene v mg)."),
    "route": ("EV, BOLUS or INFUSION. Scalar default is EV.", "EV, BOLUS alebo INFUSION. Predvolená cesta skalárnych funkcií je EV."),
    "integration": ("LINEAR (default), LOG-LINEAR or LINEAR-UP/LOG-DOWN.", "LINEAR (predvolené), LOG-LINEAR alebo LINEAR-UP/LOG-DOWN."),
    "term": ("Aligned Boolean or numeric 0/1 column, or AUTO (default).", "Zarovnaný stĺpec logických hodnôt alebo čísel 0/1, prípadne AUTO (predvolené)."),
    "Tinf": ("Positive infusion duration in hours, required for INFUSION.", "Kladné trvanie infúzie v hodinách, povinné pri INFUSION."),
    "timeUnit": ("Time unit. Default h. Also min, s or d.", "Jednotka času. Predvolene h. Aj min, s alebo d."),
    "concUnit": ("Concentration unit. Default mg/L. Also ug/mL, ng/mL, g/L or ug/L.", "Jednotka koncentrácie. Predvolene mg/L. Aj ug/mL, ng/mL, g/L alebo ug/L."),
    "doseUnit": ("Dose unit. Default mg. Also g or ug.", "Jednotka dávky. Predvolene mg. Aj g alebo ug."),
    "infusionDuration": ("Positive infusion duration in timeUnit, required for INFUSION.", "Kladné trvanie infúzie v jednotke timeUnit, povinné pri INFUSION."),
    "ivOrigin": ("Bolus origin. MEASURED, SUPPLIED, BACK-EXTRAPOLATE or FIRST-SAMPLE.", "Začiatok bolusu. MEASURED, SUPPLIED, BACK-EXTRAPOLATE alebo FIRST-SAMPLE."),
    "suppliedC0": ("Time-zero concentration for SUPPLIED.", "Koncentrácia v nulovom čase pre SUPPLIED."),
    "lloq": ("Lower limit of quantification in concUnit.", "Dolná hranica kvantifikácie v jednotke concUnit."),
    "cutoff": ("Optional observation cutoff in timeUnit.", "Voliteľná horná hranica pozorovania v jednotke timeUnit."),
    "partialStart": ("Start of partial exposure in timeUnit. Use with partialEnd.", "Začiatok čiastočnej expozície v jednotke timeUnit. Použite s partialEnd."),
    "partialEnd": ("End of partial exposure in timeUnit. Use with partialStart.", "Koniec čiastočnej expozície v jednotke timeUnit. Použite s partialStart."),
    "handle": ("Reference to the NCA result in this workbook session.", "Odkaz na výsledok NCA v tejto relácii zošita."),
}


def metadata(locale):
    def parameter(name, optional=False, help_key=None):
        return {
            "name": name,
            "description": PARAMETER_HELP[help_key or name][locale],
            "type": "any",
            "dimensionality": "matrix" if name in {"time", "conc", "term", "terminalMask"} else "scalar",
            **({"optional": True} if optional else {}),
        }

    def descriptor(suffix, description, parameters, result_type="number", handle=False):
        return {
            "id": "PK" + suffix.replace("_", "").upper(),
            "name": "PK." + suffix,
            "description": description,
            "helpUrl": HELP + ("pk-nca-sk/#funkcie-harka" if locale else "pk-nca/#worksheet-functions"),
            "options": {"cancelable": True, **({"requiresAddress": True} if handle else {})},
            "result": {"type": result_type, "dimensionality": "matrix" if suffix == "PARAMS" else "scalar"},
            "parameters": parameters,
        }

    functions = []
    profile = [parameter("time"), parameter("conc")]
    for suffix, en, sk in ENDPOINTS:
        dose = [parameter("dose")] if suffix in {"CL", "Vd", "CL_pre", "Vd_pre"} else []
        options = [parameter(name, True) for name in ("route", "integration", "term", "Tinf")]
        functions.append(descriptor(suffix, sk if locale else en, profile + dose + options))
    regimen = profile + [parameter("dose"), parameter("route")]
    options = [
        parameter(name, True, "term" if name == "terminalMask" else None)
        for name in (
            "timeUnit", "concUnit", "doseUnit", "integration", "terminalMask", "infusionDuration",
            "ivOrigin", "suppliedC0", "lloq", "cutoff", "partialStart", "partialEnd",
        )
    ]
    nca = ("Analyzes a single-dose profile and returns an NCA handle.",
           "Analyzuje profil po jednej dávke a vráti identifikátor NCA.")
    params = ("Spills endpoints from a stored NCA result.",
              "Rozleje ukazovatele z uloženého výsledku NCA.")
    functions.extend([
        descriptor("NCA", nca[locale], regimen + options, "string", handle=True),
        descriptor("PARAMS", params[locale], [parameter("handle")], "any", handle=True),
    ])
    return {
        "$schema": "https://developer.microsoft.com/json-schemas/office-js/custom-functions.schema.json",
        "allowErrorForDataTypeAny": True,
        "functions": functions,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    for locale, filename in enumerate(("pkFunctions.json", "pkFunctions-sk.json")):
        path = ROOT / filename
        expected = json.dumps(metadata(locale), indent=2, ensure_ascii=False) + "\n"
        if args.check:
            if path.read_text(encoding="utf-8") != expected:
                raise SystemExit(f"Stale Office PK formula metadata: {filename}")
        else:
            path.write_text(expected, encoding="utf-8", newline="\n")
