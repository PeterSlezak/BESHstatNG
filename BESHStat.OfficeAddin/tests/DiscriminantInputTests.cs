using System.Globalization;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using BESHStat.OfficeAddin.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class DiscriminantInputTests
{
    [TestMethod]
    public void OffsetRowsAndOrderedRolesKeepDuplicateHeadingsAndLiteralLabels()
    {
        var input = Fixture(interiorMissing: true);
        var options = Options();
        var result = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(result.Validation.IsValid);
        Assert.AreEqual("Identities.xlsx", result.Source.WorkbookName);
        Assert.AreEqual("wb-1", result.Source.WorkbookId);
        Assert.AreEqual("Data", result.Source.WorksheetName);
        Assert.AreEqual("ws-2", result.Source.WorksheetId);
        Assert.AreEqual("G12:J18", result.Source.SourceAddress);
        Assert.IsTrue(result.Request.FirstRowSkipped);
        CollectionAssert.AreEqual(new[] { 13, 14, 15, 16, 17, 18 }, result.SelectedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17, 18 }, result.RetainedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 15 }, result.ExcludedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17, 18 }, result.Request.Input.SourceRowIds);
        CollectionAssert.AreEqual(new[] { "Group", "Same", "Same" }, result.Request.Input.VariableNames);
        CollectionAssert.AreEqual(new[] { 9, 7 }, result.Matrix.Columns.Select(c => c.WorksheetColumn).ToArray());
        CollectionAssert.AreEqual(new[] { 8, 9, 7 }, result.Request.Input.Columns.Select(c => int.Parse(c.SourceKey.Split(':')[^1], CultureInfo.InvariantCulture)).ToArray());
        CollectionAssert.AreEqual(new[] { "=A", "001", "001", "  E  ", "" }, result.Request.Input.RowLabels);
        CollectionAssert.AreEqual(new[] { "001", "Ž", "Ž", "001", "Ž" }, result.Request.Input.GroupLabels);
        Assert.AreEqual(0d, result.Matrix.Rows[0].Values[1].Value);
        Assert.AreEqual("001", result.Matrix.Rows[0].Group.TextValue);
        Assert.AreEqual("=A", result.Matrix.Rows[0].Label.TextValue);
        AssertClass(result, "001", 2, 0.4);
        AssertClass(result, "Ž", 3, 0.6);
    }

    [TestMethod]
    public void MissingAndInvalidValuesHaveDistinctWorksheetCoordinates()
    {
        var input = Fixture(interiorMissing: true);
        var options = Options();
        options.Model.Missing = ClusterMissingValuePolicy.ErrorOnMissing;
        var result = DiscriminantInputApplicationService.Prepare(input, options);
        AssertIssue(result, "discriminant.missing", worksheetRow: 15, worksheetColumn: 7);
        Assert.IsNull(result.Request);

        options.Model.Missing = ClusterMissingValuePolicy.ListwiseDeletion;
        input.Rows[3][0] = SpreadsheetCellValue.TextCell("0");
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.predictor-value", 15, 7);
        input.Rows[3][0] = SpreadsheetCellValue.ErrorCell("#N/A", "ExcelNA");
        var typedError = DiscriminantInputApplicationService.Prepare(input, options);
        AssertIssue(typedError, "discriminant.cell-error", 15, 7);
        Assert.AreEqual("ExcelNA", typedError.Source.Cell(3, 0).NativeErrorCode);
        input.Rows[3][0] = SpreadsheetCellValue.NumberCell(0);
        input.Rows[3][1] = SpreadsheetCellValue.TextCell("  ");
        var groupMissing = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(groupMissing.Validation.IsValid);
        AssertIssue(groupMissing, "discriminant.row-excluded", 15, 8);
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17, 18 }, groupMissing.RetainedRows.ToArray());

        options.PredictorColumnIndices = [2, 2];
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.predictor-columns");
        options.PredictorColumnIndices = [0, 3];
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.predictor-columns");
        options.PredictorColumnIndices = [0];
        options.LabelColumnIndex = -1;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.group-discovery");
    }

    [TestMethod]
    public void TypedClassIdentityRefusesCanonicalCollisions()
    {
        var options = Options();
        options.GroupingColumnIndex = 1;
        var input = Fixture();
        for (int row = 2; row < input.Rows.Count; row += 2)
            input.Rows[row][1] = SpreadsheetCellValue.NumberCell(1);
        var result = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(result.Validation.IsValid);
        AssertClass(result, "001", 3, 0.5);
        AssertClass(result, "1", 3, 0.5);
        Assert.AreEqual(SpreadsheetCellKind.Text, result.Classes[0].Source.Kind);
        Assert.AreEqual(SpreadsheetCellKind.Number, result.Classes[1].Source.Kind);

        input.Rows[3][1] = SpreadsheetCellValue.TextCell("1");
        var collision = DiscriminantInputApplicationService.Prepare(input, options);
        AssertIssue(collision, "discriminant.class-collision", 15, 8);
        StringAssert.EndsWith(collision.Validation.Issues.Single().Message, "\nH14, H15");
        input.Rows[3][0] = SpreadsheetCellValue.BlankCell();
        var excludedCollision = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(excludedCollision.Validation.IsValid);
        CollectionAssert.AreEqual(new[] { 15 }, excludedCollision.ExcludedRows.ToArray());
        AssertClass(excludedCollision, "001", 2, 0.4);
        AssertClass(excludedCollision, "1", 3, 0.6);
        input.Rows[3][0] = SpreadsheetCellValue.NumberCell(1);
        input.Rows[3][1] = SpreadsheetCellValue.TextCell(" 001 ");
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.class-collision", 15, 8);

        input = Fixture();
        for (int row = 2; row < input.Rows.Count; row += 2)
            input.Rows[row][1] = SpreadsheetCellValue.TextCell("ž");
        for (int row = 1; row < input.Rows.Count; row += 2)
            input.Rows[row][1] = SpreadsheetCellValue.TextCell("Ž");
        result = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(result.Validation.IsValid);
        CollectionAssert.AreEqual(new[] { "Ž", "ž" }, result.Classes.Select(group => group.Label).ToArray());
    }

    [TestMethod]
    public void PriorWeightsFollowClassIdentityAfterRowReordering()
    {
        var options = Options();
        options.Model.Priors = DiscriminantPriorMode.UserSpecified;
        options.UserPriors = MultivariateUserPriorIntent.FromEntries(["Ž", "001"], [9, 3]);
        var input = Fixture(interiorMissing: true);
        var first = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(first.Validation.IsValid);
        AssertClass(first, "001", 2, 0.25);
        AssertClass(first, "Ž", 3, 0.75);
        CollectionAssert.AreEqual(new[] { "001", "Ž" }, first.Classes.Select(group => group.Label).ToArray());
        CollectionAssert.AreEqual(new[] { "Ž", "001" }, first.UserPriors.Entries.Select(entry => (string)entry.SourceValue).ToArray());

        options.Model.Priors = DiscriminantPriorMode.ProportionalToGroupSizes;
        var proportional = DiscriminantInputApplicationService.Prepare(input, options);
        CollectionAssert.AreEqual(new[] { "001", "Ž" }, proportional.Classes.Select(group => group.Label).ToArray());
        AssertClass(proportional, "001", 2, 0.4);
        AssertClass(proportional, "Ž", 3, 0.6);
        Assert.IsNull(proportional.UserPriors);
        options.Model.Priors = DiscriminantPriorMode.UserSpecified;

        (input.Rows[1], input.Rows[2]) = (input.Rows[2], input.Rows[1]);
        var reordered = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(reordered.Validation.IsValid);
        CollectionAssert.AreEqual(new[] { "Ž", "001" }, reordered.Classes.Select(group => group.Label).ToArray());
        AssertClass(reordered, "001", 2, 0.25);
        AssertClass(reordered, "Ž", 3, 0.75);

        options.Model.Priors = DiscriminantPriorMode.Equal;
        var equal = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsNull(equal.UserPriors);
        AssertClass(equal, "001", 2, 0.5);
        AssertClass(equal, "Ž", 3, 0.5);
        options.Model.Missing = ClusterMissingValuePolicy.ErrorOnMissing;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.missing", 15, 7);
    }

    [TestMethod]
    public void InvalidPriorEntriesAreRefused()
    {
        var input = Fixture();
        var options = Options();
        options.Model.Priors = DiscriminantPriorMode.UserSpecified;
        foreach (var (labels, weights, code) in new (object[], double[], string)[]
        {
            (["001"], [1], "prior-missing"),
            (["001", "Ž", " "], [1, 1, 1], "prior-label"),
            (["001", "Ž", " 001 "], [1, 1, 1], "prior-duplicate"),
            (["001", "Ž", "ž"], [1, 1, 1], "prior-unknown"),
            (["001", "Ž"], [1, double.NaN], "prior-weight"),
            (["001", "Ž"], [1, double.PositiveInfinity], "prior-weight"),
            (["001", "Ž"], [1, 0], "prior-weight"),
            (["001", "Ž"], [1, -1], "prior-weight"),
            (["001", "Ž"], [double.MaxValue, double.MaxValue], "prior-sum"),
            (["001", "Ž"], [double.Epsilon, double.MaxValue], "prior-sum")
        })
        {
            options.UserPriors = MultivariateUserPriorIntent.FromEntries(labels, weights);
            var result = DiscriminantInputApplicationService.Prepare(input, options);
            AssertIssue(result, "discriminant." + code);
            Assert.IsNull(result.Request);
        }
    }

    [TestMethod]
    public void KFoldRechecksCompleteRowsAndRecoversAfterAnImpossibleUnstratifiedSplit()
    {
        var input = Fixture();
        input.Rows.Add(Row(8, "001", 11, "repeat"));
        input.Rows.Add(Row(9, "\u017d", 12, "repeat"));
        input.Rows.Add(Row(10, "\u017d", 13, "repeat"));
        input.RowCount = 10;
        input.Address = "G12:J21";
        var options = Options();
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = 2;
        options.Model.Stratified = false;
        var admitted = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(admitted.Validation.IsValid);
        AssertClass(admitted, "001", 4, 4d / 9);
        AssertClass(admitted, "\u017d", 5, 5d / 9);

        input.Rows[3][0] = SpreadsheetCellValue.BlankCell();
        var refused = DiscriminantInputApplicationService.Prepare(input, options);
        CollectionAssert.AreEqual(new[] { 15 }, refused.ExcludedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17, 18, 19, 20, 21 }, refused.RetainedRows.ToArray());
        Assert.IsFalse(refused.Validation.IsValid, "An unstratified two-fold split cannot train on two observations of the three-member class in every fold.");
        AssertIssue(refused, "discriminant.fold-count");
        StringAssert.Contains(refused.Validation.Issues.Single(issue => issue.Code == "discriminant.fold-count").Message, "Try more folds");
        Assert.IsNull(refused.Request);

        options.Model.Folds = 3;
        var recovered = DiscriminantInputApplicationService.Prepare(input, options);
        Assert.IsTrue(recovered.Validation.IsValid);
        AssertClass(recovered, "001", 3, 3d / 8);
        AssertClass(recovered, "\u017d", 5, 5d / 8);
    }

    [DataTestMethod]
    [DataRow(3, 5, 2, false, 56, 0, false)]
    [DataRow(3, 6, 2, false, 84, 0, false)]
    [DataRow(4, 4, 2, false, 70, 36, true)]
    [DataRow(3, 3, 3, false, 20, 8, true)]
    [DataRow(3, 5, 2, true, 0, 0, false)]
    [DataRow(3, 5, 3, true, 0, 0, true)]
    [DataRow(3, 5, 4, true, 0, 0, false)]
    [DataRow(3, 5, 4, false, 56, 32, true)]
    public void KFoldFeasibilityMatchesCyclicSlotPlacements(int firstClass, int secondClass, int folds, bool stratified,
        int possiblePlacements, int usablePlacements, bool expectedValid)
    {
        int observations = firstClass + secondClass;
        if (!stratified)
        {
            int total = 0;
            int usable = 0;
            for (int positions = 0; positions < 1 << observations; positions++)
            {
                if (System.Numerics.BitOperations.PopCount((uint)positions) != firstClass) continue;
                total++;
                bool enoughTraining = true;
                for (int fold = 0; fold < folds; fold++)
                {
                    int trainingFirst = 0;
                    int trainingSecond = 0;
                    for (int slot = 0; slot < observations; slot++)
                    {
                        if (slot % folds == fold) continue;
                        if ((positions & (1 << slot)) != 0) trainingFirst++;
                        else trainingSecond++;
                    }
                    enoughTraining &= trainingFirst >= 2 && trainingSecond >= 2;
                }
                if (enoughTraining) usable++;
            }
            Assert.AreEqual(possiblePlacements, total);
            Assert.AreEqual(usablePlacements, usable);
        }

        var input = Fixture();
        input.Rows.RemoveRange(1, input.Rows.Count - 1);
        for (int i = 0; i < observations; i++)
            input.Rows.Add(Row(i, i < firstClass ? "First" : "Second", i + 1, "same caption"));
        input.RowCount = observations + 1;
        input.Address = $"G12:J{12 + observations}";
        var options = Options();
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = folds;
        options.Model.Stratified = stratified;
        foreach (var method in new[] { DiscriminantAnalysisMethod.Linear, DiscriminantAnalysisMethod.Quadratic })
        {
            options.Model.Method = method;
            var result = DiscriminantInputApplicationService.Prepare(input, options);
            Assert.AreEqual(expectedValid, result.Validation.IsValid, method.ToString());
            if (expectedValid) Assert.AreEqual(folds, result.ValidationRequest.Options.Folds);
            else AssertIssue(result, "discriminant.fold-count");
        }
    }

    [DataTestMethod]
    [DataRow(1, false)]
    [DataRow(2, true)]
    [DataRow(1000, true)]
    [DataRow(1001, false)]
    public void KFoldFieldBoundsApplyOnlyWhenKFoldIsActive(int folds, bool inBounds)
    {
        var input = Fixture();
        var options = Options();
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = folds;
        Assert.AreEqual(inBounds, DiscriminantInputApplicationService.ValidateOptions(options).IsValid);
        var active = DiscriminantInputApplicationService.Prepare(input, options);
        if (inBounds) AssertIssue(active, "discriminant.fold-count");
        else AssertIssue(active, "discriminant.folds");

        options.Model.Validation = DiscriminantValidationMode.None;
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(input, options).Validation.IsValid);
    }


    [TestMethod]
    public void ValidationFeasibilityUsesRetainedClassCounts()
    {
        var input = Fixture(interiorMissing: true);
        var options = Options();
        options.Model.Validation = DiscriminantValidationMode.LeaveOneOut;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.loo-count");
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = 2;
        options.Model.Stratified = true;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.fold-count");
        options.Model.Validation = DiscriminantValidationMode.Holdout;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.holdout-count");

        input = Fixture();
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(input, options).Validation.IsValid);
        options.Model.Validation = DiscriminantValidationMode.KFold;
        options.Model.Folds = 3;
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(input, options).Validation.IsValid);
        options.Model.Folds = 7;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.fold-count");
        options.Model.Folds = 1;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.folds");
        options.Model.Validation = DiscriminantValidationMode.Holdout;
        options.Model.HoldoutFraction = double.PositiveInfinity;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.holdout");
        options.Model.Validation = DiscriminantValidationMode.None;
        options.Model.Method = DiscriminantAnalysisMethod.Quadratic;
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(input, options).Validation.IsValid);
        options.Model.Method = (DiscriminantAnalysisMethod)42;
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.method");

        options.Model.Method = DiscriminantAnalysisMethod.Linear;
        options.Model.Standardization = ClusterStandardizationMode.ZScores;
        for (int row = 1; row < input.Rows.Count; row++) input.Rows[row][0] = SpreadsheetCellValue.NumberCell(1);
        AssertIssue(DiscriminantInputApplicationService.Prepare(input, options), "discriminant.scaling-constant", worksheetColumn: 7);
    }

    [TestMethod]
    public void DraftLocaleActivitySeedAndResetRoundTripWithoutFit()
    {
        var sk = CultureInfo.GetCultureInfo("sk");
        using var draft = new DiscriminantInputOptionDraft(new() { ConfiguredSeed = 17 });
        var initial = (DiscriminantInputAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(DiscriminantAnalysisMethod.Linear, initial.Model.Method);
        Assert.AreEqual(ClusterStandardizationMode.None, initial.Model.Standardization);
        Assert.AreEqual(ClusterMissingValuePolicy.ErrorOnMissing, initial.Model.Missing);
        Assert.AreEqual(DiscriminantPriorMode.ProportionalToGroupSizes, initial.Model.Priors);
        Assert.AreEqual(DiscriminantValidationMode.None, initial.Model.Validation);
        Assert.AreEqual(1e-8, initial.Model.Regularization);
        Assert.AreEqual(0.3, initial.Model.HoldoutFraction);
        Assert.AreEqual(5, initial.Model.Folds);
        Assert.IsFalse(draft.Stratified);
        Assert.AreEqual("", draft.Seed);

        draft.Group = "2";
        draft.Predictors = "3, 1";
        draft.Label = "4";
        draft.Seed = "invalid";
        draft.Folds = "invalid";
        draft.SetFraction("invalid", sk);
        Assert.IsTrue(draft.IsValid);

        draft.ValidationMode = DiscriminantValidationMode.KFold;
        Assert.AreEqual("discriminant.folds", draft.ErrorKey);
        draft.Folds = "3";
        Assert.AreEqual("ClusterInvalidSeed", draft.ErrorKey);
        draft.Seed = "";
        var configured = DiscriminantInputApplicationService.Prepare(Fixture(), (DiscriminantInputAnalysisOptions)draft.Snapshot());
        Assert.IsTrue(configured.Validation.IsValid);
        Assert.IsFalse(configured.ValidationRequest.HasExplicitSeed);
        Assert.AreEqual(17, configured.ValidationRequest.ConfiguredSeed.GetValueOrDefault());

        draft.ValidationMode = DiscriminantValidationMode.Holdout;
        draft.SetFraction("0,25", sk);
        draft.SetRegularization("1,5e-8", sk);
        draft.Seed = "0";
        draft.PriorMode = DiscriminantPriorMode.UserSpecified;
        draft.AddPrior();
        draft.SetPriorLabel(0, "Ž");
        draft.SetPriorWeight(0, "1,5", sk);
        draft.AddPrior();
        draft.SetPriorLabel(1, "001");
        draft.SetPriorWeight(1, "0,5", sk);
        Assert.IsTrue(draft.IsValid);
        Assert.AreEqual("0,25", draft.FractionText(sk));
        var request = DiscriminantInputApplicationService.Prepare(Fixture(), (DiscriminantInputAnalysisOptions)draft.Snapshot());
        Assert.IsTrue(request.Validation.IsValid);
        Assert.AreEqual(0.25, request.ValidationRequest.Options.HoldoutFraction);
        Assert.AreEqual(1.5e-8, request.Request.Options.Regularization);
        Assert.IsTrue(request.ValidationRequest.HasExplicitSeed);
        Assert.AreEqual(0, request.ValidationRequest.Options.Seed);
        Assert.IsNull(request.ValidationRequest.EffectiveSeed);
        AssertClass(request, "Ž", 3, 0.75);
        var model = new DiscriminantAnalysis();
        request.Request.ConfigureModel(model);
        request.ValidationRequest.Configure(model);
        Assert.IsNull(model.PreparedData);
        Assert.IsNull(model.ValidationClassification);

        draft.Group = "0";
        Assert.AreEqual(0, draft.Priors.Count);
        draft.AddPrior();
        draft.InvalidateInput();
        Assert.AreEqual(0, draft.Priors.Count);
        draft.Reset();
        var reset = (DiscriminantInputAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(initial.Model.Priors, reset.Model.Priors);
        Assert.AreEqual(initial.Model.Validation, reset.Model.Validation);
        Assert.AreEqual(initial.Model.Regularization, reset.Model.Regularization);
        Assert.AreEqual(initial.Model.HoldoutFraction, reset.Model.HoldoutFraction);
        Assert.AreEqual(int.MinValue, reset.Model.Seed);
        Assert.AreEqual(17, reset.ConfiguredSeed.GetValueOrDefault());
        Assert.IsNull(reset.PredictorColumnIndices);
        Assert.IsNull(reset.UserPriors);
    }

    [TestMethod]
    public void CancelledValidationDoesNotPrepareInput()
    {
        var input = Fixture();
        var options = Options();
        Assert.ThrowsException<OperationCanceledException>(() =>
            DiscriminantInputApplicationService.Prepare(input, options, new CancellationToken(canceled: true)));
        Assert.IsTrue(DiscriminantInputApplicationService.Prepare(input, options).Validation.IsValid);
        Assert.AreEqual("Ž", input.Rows[2][1].TextValue);
    }

    private static void AssertIssue(DiscriminantInputReview result, string code, int worksheetRow = 0, int worksheetColumn = 0)
    {
        var issue = result.Validation.Issues.Single(item => item.Code == code);
        Assert.AreEqual(worksheetRow, issue.WorksheetRow);
        Assert.AreEqual(worksheetColumn, issue.WorksheetColumn);
    }

    private static void AssertClass(DiscriminantInputReview result, string label, int count, double prior)
    {
        var group = result.Classes.Single(item => item.Label == label);
        Assert.AreEqual(count, group.Count);
        Assert.AreEqual(prior, group.Prior, 1e-12);
    }

    private static DiscriminantInputAnalysisOptions Options() => new()
    {
        LabelColumnIndex = 3,
        PredictorColumnIndices = [2, 0],
        Model = new() { Missing = ClusterMissingValuePolicy.ListwiseDeletion }
    };

    private static SpreadsheetRangeData Fixture(bool interiorMissing = false) => new()
    {
        WorksheetName = "Data",
        WorksheetId = "ws-2",
        WorkbookName = "Identities.xlsx",
        WorkbookId = "wb-1",
        Address = "G12:J18",
        StartRow = 12,
        StartColumn = 7,
        RowCount = 7,
        ColumnCount = 4,
        Rows =
        [
            [SpreadsheetCellValue.TextCell("Same"), SpreadsheetCellValue.TextCell("Group"), SpreadsheetCellValue.TextCell("Same"), SpreadsheetCellValue.TextCell("Label")],
            Row(0, "001", 1, "=A"),
            Row(4, "Ž", 8, "001"),
            Row(1, "001", 2, "excluded", interiorMissing),
            Row(5, "Ž", 9, "001"),
            Row(3, "001", 4, "  E  "),
            Row(6, "Ž", 10, "")
        ]
    };

    private static List<SpreadsheetCellValue> Row(double first, string group, double second, string label, bool missing = false) =>
    [
        missing ? SpreadsheetCellValue.BlankCell() : SpreadsheetCellValue.NumberCell(first),
        SpreadsheetCellValue.TextCell(group),
        SpreadsheetCellValue.NumberCell(second),
        SpreadsheetCellValue.TextCell(label)
    ];
}
