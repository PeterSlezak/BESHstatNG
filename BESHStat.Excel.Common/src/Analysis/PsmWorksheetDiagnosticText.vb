Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports BESHStatNG.Core.CausalInference

''' <summary>Translates the shared engine's generated warnings for the Slovak worksheet report.</summary>
Friend NotInheritable Class PsmWorksheetDiagnosticText
    Private Sub New()
    End Sub

    Private Shared ReadOnly Exact As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
        {"Optimal pair matching found no eligible pairs. Check common support, exact groups, and caliper settings.",
         "Optimálne párovanie nenašlo žiadne prípustné páry. Skontrolujte spoločnú podporu, presné skupiny a toleranciu vzdialenosti."},
        {"Coarsened exact matching retained no rows. Use fewer bins or wider user-specified cut points.",
         "Presné párovanie po zoskupení nezachovalo žiadne riadky. Použite menej intervalov alebo širšie hranice."},
        {"One or more coarsened strata contained only treated or only control observations and were assigned zero weight.",
         "Aspoň jedna zoskupená podtrieda obsahovala iba liečené alebo iba kontrolné pozorovania a dostala nulovú váhu."},
        {"Overlap diagnostics require at least one treated and one control observation.",
         "Diagnostika prekrytia vyžaduje aspoň jedno liečené a jedno kontrolné pozorovanie."},
        {"Estimated propensity-score ranges do not overlap.", "Rozsahy odhadnutého skóre náchylnosti sa neprekrývajú."},
        {"Some observations are outside the common-support range.", "Niektoré pozorovania sú mimo rozsahu spoločnej podpory."},
        {"Some propensity scores are close to 0 or 1; weighting and matching stability should be reviewed.",
         "Niektoré skóre náchylnosti sú blízko 0 alebo 1. Skontrolujte stabilitu váženia a párovania."},
        {"Propensity-score GLM did not converge within the configured iteration limit.",
         "Model skóre náchylnosti nedosiahol konvergenciu pri nastavenom limite iterácií."},
        {"Complete separation was detected in the propensity-score GLM; scores and matches may be unstable.",
         "Model skóre náchylnosti vykazuje úplnú separáciu. Skóre a páry môžu byť nestabilné."},
        {"Quasi-separation was detected in the propensity-score GLM; scores and matches may be unstable.",
         "Model skóre náchylnosti vykazuje kvázi-separáciu. Skóre a páry môžu byť nestabilné."},
        {"No one-to-one matched sets with finite outcome differences were available for Rosenbaum sensitivity analysis.",
         "Pre Rosenbaumovu analýzu citlivosti neboli dostupné páry 1 : 1 s konečným rozdielom výsledku."},
        {"All matched-pair differences are tied; sign-test sensitivity bounds are not informative.",
         "Rozdiely vo všetkých pároch sú nulové. Medze citlivosti znamienkového testu neposkytujú informáciu."},
        {"The upper-bound p-value did not exceed alpha within the requested Gamma grid.",
         "Horná hranica p-hodnoty v zadanom rozsahu Gamma neprekročila alfa."},
        {"Some matched sets are not one-to-one. Rosenbaum sign-test sensitivity used only sets with exactly one treated-control pair.",
         "Rosenbaumov znamienkový test citlivosti použil len skupiny s jedným liečeným a jedným kontrolným pozorovaním."},
        {"Analytic uncertainty is unavailable for subclassification.", "Analytická neistota pri podtriedach nie je dostupná."},
        {"Analytic uncertainty is unavailable for coarsened exact matching.", "Analytická neistota pri presnom párovaní po zoskupení nie je dostupná."},
        {"Analytic uncertainty is unavailable when the propensity scores are fitted.", "Pri odhadnutých skóre náchylnosti nie je dostupná analytická neistota."},
        {PsmFinalDesign.ReusedSubjectReason, "Neistota pre nezávislé skupiny nie je dostupná, keď je subjekt vo viacerých párovacích skupinách."},
        {"Analytic uncertainty requires valid weighted outcome variances in both treatment arms.",
         "Analytická neistota vyžaduje platný vážený rozptyl výsledku v oboch skupinách."},
        {PsmDoublyRobustEstimator.FittedScoreUncertainty,
         "Pri rozšírenom vážení s odhadnutými skóre náchylnosti nie je dostupná analytická neistota."},
        {PsmDoublyRobustEstimator.InvalidContribution,
         "Rozšírené váženie nie je dostupné, pretože požadovaný príspevok alebo súčet za skupinu je neplatný."},
        {PsmDoublyRobustEstimator.InvalidUncertainty,
         "Analytická neistota rozšíreného váženia nie je dostupná, pretože rozptyl alebo interval je neplatný."},
        {"Augmented weighting requires an untrimmed weighting design without exact-group or support restrictions.",
         "Rozšírené váženie vyžaduje dizajn váženia bez orezania, presných skupín a obmedzenia podpory."},
        {"Augmented weighting requires supplied probabilities strictly between zero and one.",
         "Rozšírené váženie vyžaduje zadané pravdepodobnosti výlučne medzi nulou a jednotkou."},
        {"Augmented weighting is unavailable for the selected estimand.", "Pre zvolený cieľový efekt nie je dostupné rozšírené váženie."}
    }

    Private Shared ReadOnly Prefixes As (English As String, Slovak As String)() = {
        ("Could not apply GLM ridge penalty for PSM logistic fitting:", "Pri logistickom odhade skóre náchylnosti sa nepodarilo použiť penalizáciu."),
        ("Doubly robust estimate could not be computed:", "Dvojito robustný odhad sa nepodarilo vypočítať."),
        ("Overlap diagnostics could not be computed:", "Diagnostiku prekrytia sa nepodarilo vypočítať."),
        ("Weight diagnostics could not be computed:", "Diagnostiku váh sa nepodarilo vypočítať."),
        ("Love plot rows could not be computed:", "Údaje pre Loveov graf sa nepodarilo vypočítať.")
    }

    Friend Shared Function ForCulture(message As String, culture As String) As String
        If String.IsNullOrEmpty(message) OrElse Not String.Equals(culture, "sk", StringComparison.OrdinalIgnoreCase) Then Return message
        Dim translated As String = Nothing
        If Exact.TryGetValue(message, translated) Then Return translated
        For Each prefix In Prefixes
            If message.StartsWith(prefix.English, StringComparison.Ordinal) Then Return prefix.Slovak
        Next
        Return message
    End Function
End Class
