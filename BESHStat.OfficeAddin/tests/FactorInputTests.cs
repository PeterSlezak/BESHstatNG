using System.Globalization;
using System.Reflection;
using BESHStat.OfficeAddin.Services;
using BESHStatNG.Core.Multivariate;
using BESHStatNG.Excel.Common;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace BESHStat.OfficeAddin.Tests;

[TestClass]
public sealed class FactorInputTests
{
    [TestMethod]
    [DataRow(FactorAnalysisRotationMethod.None, 0, false, 4d)]
    [DataRow(FactorAnalysisRotationMethod.Varimax, 1, true, 4d)]
    [DataRow(FactorAnalysisRotationMethod.Quartimax, 2, true, 4d)]
    [DataRow(FactorAnalysisRotationMethod.Equamax, 3, true, 4d)]
    [DataRow(FactorAnalysisRotationMethod.Promax, 4, true, 5.5)]
    public void RotationRoundTripsThroughRequestAndModelWithoutFitting(FactorAnalysisRotationMethod rotation,
        int stableValue, bool kaiser, double promax)
    {
        using var draft = new FactorInputOptionDraft { Rotation = rotation };
        draft.SetPromaxPower("5,5", CultureInfo.GetCultureInfo("sk"));
        var result = FactorInputApplicationService.Validate(Source(), (FactorInputAnalysisOptions)draft.Snapshot());
        Assert.IsTrue(result.Validation.IsValid);
        var request = result.Request;
        Assert.AreEqual(stableValue, (int)request.Options.Rotation);
        Assert.AreEqual(kaiser, request.Options.KaiserNormalization);
        Assert.AreEqual(promax, request.Options.PromaxPower);
        Assert.AreEqual(rotation == FactorAnalysisRotationMethod.Promax, draft.ShowPromax);
        var model = new FactorAnalysis();
        request.Configure(model);
        Assert.AreEqual(stableValue, (int)Field<FactorAnalysisRotationMethod>(model, "pRotationMethod"));
        Assert.AreEqual(kaiser, Field<bool>(model, "pUseKaiserNormalization"));
        Assert.AreEqual(promax, Field<double>(model, "pPromaxPower"));
        Assert.IsNull(model.InitialEigenvalues);
        Assert.IsNull(model.PatternMatrix);
        Assert.AreEqual(0, model.NumberOfFactors);
    }

    [TestMethod]
    [DataRow(FactorAnalysisExtractionMethod.PrincipalComponents, 0)]
    [DataRow(FactorAnalysisExtractionMethod.PrincipalAxis, 1)]
    [DataRow(FactorAnalysisExtractionMethod.MaximumLikelihood, 2)]
    [DataRow(FactorAnalysisExtractionMethod.GeneralizedLeastSquares, 3)]
    [DataRow(FactorAnalysisExtractionMethod.Image, 4)]
    [DataRow(FactorAnalysisExtractionMethod.Alpha, 5)]
    public void ExtractionAndActiveCommunalityReachCoreConfiguration(FactorAnalysisExtractionMethod extraction, int stableValue)
    {
        using var draft = new FactorInputOptionDraft
        {
            Extraction = extraction, Communality = FactorAnalysisCommunalityInitialization.One,
            Matrix = FactorAnalysisMatrixType.Covariance
        };
        if (extraction == FactorAnalysisExtractionMethod.GeneralizedLeastSquares)
            draft.SetRetentionValue("1", CultureInfo.InvariantCulture);
        bool useInitializer = stableValue != 0;
        var initializer = useInitializer ? FactorAnalysisCommunalityInitialization.One :
            FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation;
        Assert.AreEqual(useInitializer, draft.ShowCommunality);
        var result = FactorInputApplicationService.Validate(Source(), (FactorInputAnalysisOptions)draft.Snapshot());
        Assert.IsTrue(result.Validation.IsValid);
        Assert.AreEqual(initializer, result.Request.Options.Communality);
        var model = new FactorAnalysis();
        result.Request.Configure(model);
        Assert.AreEqual(stableValue, (int)Field<FactorAnalysisExtractionMethod>(model, "pExtractionMethod"));
        Assert.AreEqual(initializer, Field<FactorAnalysisCommunalityInitialization>(model, "pCommunalityInitialization"));
        Assert.AreEqual(FactorAnalysisMatrixType.Covariance, Field<FactorAnalysisMatrixType>(model, "pMatrixType"));
        Assert.IsNull(model.InitialCommunalities);
    }

    [TestMethod]
    public void WindowDefaultsLocaleRoundTripTransitionsAndReset()
    {
        var sk = CultureInfo.GetCultureInfo("sk");
        var en = CultureInfo.GetCultureInfo("en");
        using var draft = new FactorInputOptionDraft();
        var original = (FactorInputAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(SpreadsheetHeaderMode.Required, original.Header);
        Assert.IsNull(original.Variables);
        Assert.AreEqual(FactorAnalysisMatrixType.Correlation, original.Model.MatrixType);
        Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalAxis, original.Model.Extraction);
        Assert.AreEqual(FactorAnalysisRetentionMethod.Fixed, original.Model.Retention);
        Assert.AreEqual(2d, original.Model.RetentionValue);
        Assert.AreEqual(FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation, original.Model.Communality);
        Assert.AreEqual(FactorAnalysisMissingValuePolicy.ErrorOnMissing, original.Model.Missing);
        Assert.AreEqual(FactorAnalysisRotationMethod.Varimax, original.Model.Rotation);
        Assert.IsTrue(original.Model.KaiserNormalization);
        Assert.AreEqual(4d, original.Model.PromaxPower);
        Assert.AreEqual(FactorAnalysisScoreMethod.Regression, original.Model.Scores);
        Assert.AreEqual(250, original.Model.MaximumIterations);
        Assert.AreEqual(1e-6, original.Model.Epsilon);

        draft.Variables = "3, 1";
        draft.SetRetentionValue("3", en);
        draft.Retention = FactorAnalysisRetentionMethod.Eigenvalue;
        Assert.AreEqual("1", draft.LocalRetentionValue(sk));
        draft.SetRetentionValue("1,25", sk);
        Assert.AreEqual("1,25", draft.LocalRetentionValue(sk));
        draft.SetTolerance("0,000002", sk);
        draft.Iterations = "100000";
        var snapshot = (FactorInputAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(1.25, snapshot.Model.RetentionValue);
        Assert.AreEqual(2e-6, snapshot.Model.Epsilon);
        Assert.AreEqual(100000, snapshot.Model.MaximumIterations);
        CollectionAssert.AreEqual(new[] { 2, 0 }, snapshot.Variables);
        draft.Retention = FactorAnalysisRetentionMethod.Variance;
        Assert.AreEqual("70", draft.LocalRetentionValue(en));
        draft.Retention = FactorAnalysisRetentionMethod.Fixed;
        Assert.AreEqual("3", draft.LocalRetentionValue(en));

        draft.Extraction = FactorAnalysisExtractionMethod.PrincipalComponents;
        draft.Communality = (FactorAnalysisCommunalityInitialization)99;
        draft.Rotation = FactorAnalysisRotationMethod.Promax;
        draft.SetPromaxPower("NaN", sk);
        CollectionAssert.AreEqual(new[] { "FactorIssuePromax" }, draft.OptionIssues.ToArray());
        draft.Rotation = FactorAnalysisRotationMethod.None;
        var inactive = (FactorInputAnalysisOptions)draft.Snapshot();
        Assert.AreEqual(4d, inactive.Model.PromaxPower);
        Assert.IsFalse(inactive.Model.KaiserNormalization);
        Assert.AreEqual(FactorAnalysisCommunalityInitialization.SquaredMultipleCorrelation, inactive.Model.Communality);
        draft.Rotation = (FactorAnalysisRotationMethod)99;
        CollectionAssert.AreEqual(new[] { "FactorIssueRotation" }, draft.OptionIssues.ToArray());
        draft.Rotation = FactorAnalysisRotationMethod.Varimax;
        draft.Extraction = FactorAnalysisExtractionMethod.PrincipalAxis;
        CollectionAssert.AreEqual(new[] { "FactorIssueCommunality" }, draft.OptionIssues.ToArray());
        draft.Variables = "2,2";
        CollectionAssert.Contains(draft.OptionIssues.ToArray(), "FactorIssueVariables");

        var revision = draft.Revision;
        draft.Reset();
        var reset = (FactorInputAnalysisOptions)draft.Snapshot();
        Assert.IsTrue(draft.Revision > revision);
        Assert.AreEqual(FactorAnalysisExtractionMethod.PrincipalAxis, reset.Model.Extraction);
        Assert.AreEqual(FactorAnalysisRetentionMethod.Fixed, reset.Model.Retention);
        Assert.AreEqual(2d, reset.Model.RetentionValue);
        Assert.AreEqual(FactorAnalysisRotationMethod.Varimax, reset.Model.Rotation);
        Assert.AreEqual(250, reset.Model.MaximumIterations);
        Assert.AreEqual(1e-6, reset.Model.Epsilon);
        Assert.AreEqual(SpreadsheetHeaderMode.Required, reset.Header);
        Assert.IsNull(reset.Variables);
        Assert.AreEqual(1.25, snapshot.Model.RetentionValue);
        Assert.IsNull(original.Variables);
    }

    [TestMethod]
    [DataRow(FactorAnalysisRetentionMethod.Fixed, "1.5", "FactorIssueFixed")]
    [DataRow(FactorAnalysisRetentionMethod.Fixed, "0", "FactorIssueFixed")]
    [DataRow(FactorAnalysisRetentionMethod.Fixed, "1001", "FactorIssueFixed")]
    [DataRow(FactorAnalysisRetentionMethod.Fixed, "4", "FactorIssueFactorCount")]
    [DataRow(FactorAnalysisRetentionMethod.Fixed, "3", "")]
    [DataRow(FactorAnalysisRetentionMethod.Eigenvalue, "-1", "FactorIssueEigenvalue")]
    [DataRow(FactorAnalysisRetentionMethod.Eigenvalue, "0", "")]
    [DataRow(FactorAnalysisRetentionMethod.Eigenvalue, "100", "")]
    [DataRow(FactorAnalysisRetentionMethod.Eigenvalue, "100.01", "FactorIssueEigenvalue")]
    [DataRow(FactorAnalysisRetentionMethod.Eigenvalue, "Infinity", "FactorIssueEigenvalue")]
    [DataRow(FactorAnalysisRetentionMethod.Variance, "0", "FactorIssueVariance")]
    [DataRow(FactorAnalysisRetentionMethod.Variance, "0.01", "")]
    [DataRow(FactorAnalysisRetentionMethod.Variance, "100", "")]
    [DataRow(FactorAnalysisRetentionMethod.Variance, "100.01", "FactorIssueVariance")]
    [DataRow((FactorAnalysisRetentionMethod)99, "2", "FactorIssueRetention")]
    public void RetentionUsesMethodSpecificDomainAndSelectedWidth(FactorAnalysisRetentionMethod retention,
        string entry, string expected)
    {
        using var draft = new FactorInputOptionDraft { Retention = retention };
        draft.SetRetentionValue(entry, CultureInfo.InvariantCulture);
        var issues = draft.IsValid
            ? FactorInputApplicationService.Validate(Source(), (FactorInputAnalysisOptions)draft.Snapshot()).Validation.Issues
                .Select(issue => issue.Code).ToArray()
            : draft.OptionIssues.ToArray();
        CollectionAssert.AreEqual(expected.Length == 0 ? Array.Empty<string>() : new[] { expected }, issues);
    }

    [TestMethod]
    public void RetainedRowsAndDuplicateHeadingsPreserveSelectedAndWorksheetAxes()
    {
        var source = Source(withBlank: true);
        var options = new FactorInputAnalysisOptions
        {
            Variables = [2, 0],
            Model = new() { RetentionValue = 2, Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion }
        };
        var result = FactorInputApplicationService.Validate(source, options);
        Assert.IsTrue(result.Validation.IsValid);
        Assert.IsTrue(result.HasHeader);
        Assert.AreEqual("Book identity", result.WorkbookId);
        Assert.AreEqual("Input example", result.WorkbookDisplayName);
        Assert.AreEqual("Stable sheet", result.WorksheetId);
        Assert.AreEqual("Observations", result.WorksheetName);
        Assert.AreEqual("D12:F17", result.SourceAddress);
        Assert.AreEqual("Stable selection", result.SelectionId);
        Assert.AreEqual("Captured revision", result.SelectionRevision);
        Assert.AreEqual(6, result.SourceRows);
        Assert.AreEqual(3, result.SourceColumns);
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17 }, result.RetainedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 15 }, result.ExcludedRows.ToArray());
        CollectionAssert.AreEqual(new[] { 13, 14, 16, 17 }, result.Request.Input.SourceRowIds);
        CollectionAssert.AreEqual(new[] { "Duplicate", "Duplicate" }, result.Request.Input.VariableNames);
        CollectionAssert.AreEqual(new[] { "column-3", "column-1" }, result.Request.Input.Columns.Select(column => column.SourceKey).ToArray());
        CollectionAssert.AreEqual(new[] { 6, 4 }, result.SelectedColumns.Select(column => column.WorksheetColumn).ToArray());
        CollectionAssert.AreEqual(new[] { 3, 1 }, result.SelectedColumns.Select(column => column.SelectedColumn).ToArray());

        var data = result.CopyRetainedData();
        CollectionAssert.AreEqual(new[] { 8d, 0, 7, 1, 5, 3, 4, 4 }, data.Cast<double>().ToArray());
        data[0, 0] = 900;
        Assert.AreEqual(8d, result.CopyRetainedData()[0, 0]);
        source.WorkbookName = "";
        Assert.AreEqual("Unavailable", FactorInputApplicationService.Validate(source, options).WorkbookDisplayName);
    }

    [TestMethod]
    public void BlankZeroErrorAndInvalidTextStayDistinctUnderBothMissingPolicies()
    {
        var input = Source(withBlank: true);
        var options = new FactorInputAnalysisOptions();
        var blank = FactorInputApplicationService.Validate(input, options).Validation.Issues.Single();
        Assert.AreEqual("FactorIssueBlank", blank.Code);
        Assert.AreEqual(15, blank.WorksheetRow);
        Assert.AreEqual(4, blank.WorksheetColumn);

        options.Model.Missing = FactorAnalysisMissingValuePolicy.ListwiseDeletion;
        input.Rows[3][0] = SpreadsheetCellValue.NumberCell(0);
        var zero = FactorInputApplicationService.Validate(input, options);
        Assert.IsTrue(zero.Validation.IsValid);
        Assert.AreEqual(0d, zero.CopyRetainedData()[2, 0]);
        input.Rows[3][0] = SpreadsheetCellValue.TextCell("0");
        var text = FactorInputApplicationService.Validate(input, options).Validation.Issues.Single();
        Assert.AreEqual("FactorIssueNumeric", text.Code);
        Assert.AreEqual(15, text.WorksheetRow);
        input.Rows[3][0] = SpreadsheetCellValue.ErrorCell("Divided by zero", "#DIV/0!");
        var error = FactorInputApplicationService.Validate(input, options).Validation.Issues.Single();
        Assert.AreEqual("FactorIssueCellError", error.Code);
        Assert.AreEqual(15, error.WorksheetRow);
        StringAssert.Contains(error.Message, "#DIV/0!");
    }

    [TestMethod]
    public void PreFitChecksRejectConstantSmallAndGlsInadmissibleInputsAndHonorCancellation()
    {
        var input = Source();
        var options = new FactorInputAnalysisOptions();
        for (int i = 1; i < input.RowCount; i++) input.Rows[i][0] = SpreadsheetCellValue.NumberCell(7);
        Assert.AreEqual("FactorIssueVariation", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        options.Model.MatrixType = FactorAnalysisMatrixType.Covariance;
        Assert.AreEqual("FactorIssueVariation", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);

        input = Source();
        input.Address = "D12:F14";
        input.RowCount = 3;
        input.Rows.RemoveRange(3, 3);
        Assert.AreEqual("FactorIssueSample", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        input = Source();
        options.Model.Extraction = FactorAnalysisExtractionMethod.GeneralizedLeastSquares;
        options.Model.RetentionValue = 3;
        Assert.AreEqual("FactorIssueGlsFactorCount", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        options.Model.RetentionValue = 2;
        Assert.AreEqual("FactorIssueGlsIdentification", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        options.Model.Retention = FactorAnalysisRetentionMethod.Eigenvalue;
        options.Variables = [0, 1];
        Assert.AreEqual("FactorIssueGlsIdentification", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        options.Variables = null;
        options.Model.RetentionValue = 1;
        input.Address = "D12:BP17";
        input.ColumnCount = 65;
        foreach (var row in input.Rows) row.AddRange(Enumerable.Repeat(SpreadsheetCellValue.NumberCell(1), 62));
        Assert.AreEqual("FactorIssueGlsDimensions", FactorInputApplicationService.Validate(input, options).Validation.Issues.Single().Code);
        Assert.ThrowsException<OperationCanceledException>(() =>
            FactorInputApplicationService.Validate(input, options, new CancellationToken(canceled: true)));
    }

    [TestMethod]
    public void ActiveNumbersRejectNonFiniteAndOutOfDomainValues()
    {
        using var draft = new FactorInputOptionDraft { Rotation = FactorAnalysisRotationMethod.Promax, Iterations = "100001" };
        draft.SetTolerance("Infinity", CultureInfo.InvariantCulture);
        draft.SetPromaxPower("1", CultureInfo.InvariantCulture);
        CollectionAssert.AreEqual(new[] { "FactorIssueIterations", "FactorIssueTolerance", "FactorIssuePromax" }, draft.OptionIssues.ToArray());
        draft.Iterations = "1";
        draft.SetTolerance("0", CultureInfo.InvariantCulture);
        draft.SetPromaxPower("1000", CultureInfo.InvariantCulture);
        CollectionAssert.AreEqual(new[] { "FactorIssueTolerance" }, draft.OptionIssues.ToArray());
        draft.SetTolerance("1e-6", CultureInfo.InvariantCulture);
        Assert.IsTrue(draft.IsValid);
    }

    private static T Field<T>(FactorAnalysis model, string name) =>
        (T)typeof(FactorAnalysis).GetField(name, BindingFlags.NonPublic | BindingFlags.Instance)!.GetValue(model)!;

    private static SpreadsheetRangeData Source(bool withBlank = false) => new()
    {
        WorkbookId = "Book identity", WorkbookName = "Input example", WorksheetId = "Stable sheet", WorksheetName = "Observations",
        Address = "D12:F17", StartRow = 12, StartColumn = 4, RowCount = 6, ColumnCount = 3,
        SelectionId = "Stable selection", SelectionRevision = "Captured revision",
        Rows =
        [
            [SpreadsheetCellValue.TextCell("Duplicate"), SpreadsheetCellValue.TextCell("Middle"), SpreadsheetCellValue.TextCell("Duplicate")],
            [SpreadsheetCellValue.NumberCell(0), SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(8)],
            [SpreadsheetCellValue.NumberCell(1), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(7)],
            [withBlank ? SpreadsheetCellValue.BlankCell() : SpreadsheetCellValue.NumberCell(2), SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(6)],
            [SpreadsheetCellValue.NumberCell(3), SpreadsheetCellValue.NumberCell(6), SpreadsheetCellValue.NumberCell(5)],
            [SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(4), SpreadsheetCellValue.NumberCell(4)]
        ]
    };
}
