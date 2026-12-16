using System.Globalization;
using BESHStatNG.Core.Agreement;
using BESHStatNG.Excel.Common;

namespace BESHStat.OfficeAddin.Services;

public sealed class DemingOptionDraft(DemingAnalysisOptions options) : AgreementMethodOptionDraft(options.Alpha)
{
    private DemingVarianceModel varianceModel = options.VarianceModel;
    private DemingIntervalMethod interval = options.Interval;
    private bool fitIntercept = options.FitIntercept;
    private string lambda = options.Lambda.ToString("R", CultureInfo.InvariantCulture);
    private string cvX = options.VarianceModel == DemingVarianceModel.ConstantCV ? options.CvX.ToString("R", CultureInfo.InvariantCulture) : ".05";
    private string cvY = options.VarianceModel == DemingVarianceModel.ConstantCV ? options.CvY.ToString("R", CultureInfo.InvariantCulture) : ".05";
    private string replicates = options.BootstrapReplicates.ToString(CultureInfo.InvariantCulture);

    public DemingVarianceModel VarianceModel
    {
        get => varianceModel;
        set
        {
            if (value == varianceModel) return;
            if (value != DemingVarianceModel.ConstantLambda)
            {
                lambda = "1";
                ResetAnalytical();
            }
            if (value != DemingVarianceModel.ConstantCV) cvX = cvY = ".05";
            SetChoice(ref varianceModel, value);
        }
    }

    public DemingIntervalMethod Interval
    {
        get => interval;
        set
        {
            if (value is not (DemingIntervalMethod.BootstrapPercentile or DemingIntervalMethod.BootstrapBCa))
                replicates = "2000";
            SetChoice(ref interval, value);
        }
    }

    public bool FitIntercept
    {
        get => fitIntercept;
        set
        {
            if (!value) ResetAnalytical();
            SetFlag(ref fitIntercept, value);
        }
    }

    public string LambdaText { get => lambda; set => SetChoice(ref lambda, value); }
    public string CvXText { get => cvX; set => SetChoice(ref cvX, value); }
    public string CvYText { get => cvY; set => SetChoice(ref cvY, value); }
    public string ReplicatesText { get => replicates; set => SetChoice(ref replicates, value); }
    public bool RequiresStandardDeviations => VarianceModel == DemingVarianceModel.KnownPointwiseSD;
    public bool CanUseAnalytical => FitIntercept && VarianceModel == DemingVarianceModel.ConstantLambda;
    public bool UsesBootstrap => Interval is DemingIntervalMethod.BootstrapPercentile or DemingIntervalMethod.BootstrapBCa;
    public bool LambdaValid => NumberOrNaN(lambda) is > 0 and <= 1000;
    public bool CvXValid => NumberOrNaN(cvX) is >= .001 and <= .999;
    public bool CvYValid => NumberOrNaN(cvY) is >= .001 and <= .999;
    public bool ReplicatesValid => IntegerOrZero(replicates) is >= 200 and <= 1_000_000;

    public override bool IsValid => base.IsValid && Enum.IsDefined(VarianceModel) && Enum.IsDefined(Interval)
        && (CanUseAnalytical || Interval is not (DemingIntervalMethod.AnalyticalClosedForm or DemingIntervalMethod.AnalyticalLinnet))
        && (VarianceModel != DemingVarianceModel.ConstantLambda || LambdaValid)
        && (VarianceModel != DemingVarianceModel.ConstantCV || CvXValid && CvYValid)
        && (!UsesBootstrap || ReplicatesValid);

    public override SpreadsheetAnalysisOptions Snapshot() => new DemingAnalysisOptions(VarianceModel, Interval,
        FitIntercept, ValidAlpha, NumberOrNaN(lambda), NumberOrNaN(cvX), NumberOrNaN(cvY), IntegerOrZero(replicates));

    public override void Reset()
    {
        VarianceModel = DemingVarianceModel.ConstantLambda;
        Interval = DemingIntervalMethod.Jackknife;
        FitIntercept = true;
        LambdaText = "1";
        CvXText = CvYText = ".05";
        ReplicatesText = "2000";
        RestoreInheritedAlpha();
    }

    private void ResetAnalytical()
    {
        if (Interval is DemingIntervalMethod.AnalyticalClosedForm or DemingIntervalMethod.AnalyticalLinnet)
            Interval = DemingIntervalMethod.Jackknife;
    }
}
