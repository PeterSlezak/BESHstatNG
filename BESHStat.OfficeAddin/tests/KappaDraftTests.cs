using System.Globalization;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class KappaDraftTests
{
    [TestMethod]
    public void ModeChangesInvalidateOldBootstrapInputAndSnapshotsStayImmutable()
    {
        using var draft = new KappaOptionDraft(new KappaAnalysisOptions());
        draft.Weighting = KappaWeightingScheme.Quadratic;
        draft.Interval = AgreementCiMethod.BootstrapPercentile;
        draft.ReplicatesText = "235";
        var snapshot = (KappaAnalysisOptions)draft.Snapshot();
        var revision = draft.Revision;

        draft.ReplicatesText = "199";
        Assert.IsFalse(draft.IsValid);
        draft.Interval = AgreementCiMethod.Analytical;
        Assert.IsTrue(draft.IsValid);
        Assert.IsTrue(draft.Revision > revision);
        Assert.AreEqual(2000, ((KappaAnalysisOptions)draft.Snapshot()).BootstrapReplicates);
        draft.Interval = AgreementCiMethod.BootstrapBCa;
        Assert.AreEqual("2000", draft.ReplicatesText);
        Assert.AreEqual(235, snapshot.BootstrapReplicates);
        Assert.AreEqual(AgreementCiMethod.BootstrapPercentile, snapshot.CiMethod);
    }

    [TestMethod]
    public void ResetRestoresNativeChoiceAndTheCurrentGlobalAlpha()
    {
        using var draft = new KappaOptionDraft(new KappaAnalysisOptions());
        var slovak = CultureInfo.GetCultureInfo("sk");
        draft.FollowGlobalAlpha(.07);
        draft.SetLocalAlpha("0,12", slovak);
        draft.FollowGlobalAlpha(.003);
        draft.Weighting = KappaWeightingScheme.FleissCohen;
        draft.Interval = AgreementCiMethod.Jackknife;
        Assert.AreEqual(.12, ((KappaAnalysisOptions)draft.Snapshot()).Alpha);
        Assert.IsFalse(draft.AlphaInherited);

        draft.Reset();
        var restored = (KappaAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(KappaWeightingScheme.Unweighted, restored.Weighting);
        Assert.AreEqual(AgreementCiMethod.Analytical, restored.CiMethod);
        Assert.AreEqual(.003, restored.Alpha);
        Assert.AreEqual("0,003", draft.LocalAlpha(slovak));
        Assert.IsTrue(draft.AlphaInherited);
    }
}
