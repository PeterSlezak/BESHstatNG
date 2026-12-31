import assert from "node:assert/strict";
import test from "node:test";
import { configureWorksheetNativePointLabels, fitWorksheetCorrespondencePlotArea, nativeBacking, usesEqualPlotUnits,
    validNativeScatter } from "../wwwroot/js/worksheetNativeCharts.mjs";

test("PCA and correspondence native plot-area requests keep equal physical units", async () => {
    for (const artifactId of ["pca-scores", "pca-loadings", "pca-biplot", "ca-map", "mca-map"])
        assert.equal(usesEqualPlotUnits({ renderer: "office.xy", artifactId }), true);
    for (const [renderer, artifactId] of [["office.xy", "pca-scree"], ["office.columns", "ca-map"], ["office.png", "pca-scores"]])
        assert.equal(usesEqualPlotUnits({ renderer, artifactId }), false);

    const scatter = Object.freeze({ xMinimum: -3, xMaximum: 3, yMinimum: -2, yMaximum: 2 });
    for (const clamped of [false, true]) {
        const area = { insideLeft: 55, insideTop: 24, insideWidth: 432, insideHeight: 173, load() {} };
        let syncs = 0;
        let checkpoints = 0;
        const context = { async sync() {
            if (++syncs !== 2) return;
            assert.equal(area.position, "Custom");
            assert.equal(area.insideLeft, 141.25);
            assert.equal(area.insideTop, 24);
            assert.equal(area.insideWidth, 259.5);
            assert.equal(area.insideHeight, 173);
            area.insideWidth = clamped ? 265 : 260;
        } };
        assert.equal(await fitWorksheetCorrespondencePlotArea(context, { plotArea: area }, scatter, () => checkpoints++),
            clamped ? "clamped" : "applied");
        assert.equal(checkpoints, 2);
    }
});

test("correspondence map uses separate linked coordinates, labels and positional keys", () => {
    const series = { name: "Rows", x: [1, -2], y: [-3, 4], color: "#112233",
        connect: false, markers: true, dashed: false, diamond: true,
        provenance: ["=Text", "=Text"], pointKeys: ["r:12", "r:18"] };
    const plot = { artifactId: "ca-map", renderer: "office.xy", description: "Axis 1 and Axis 2",
        provenanceTitle: "Point label", scatter: { xTitle: "Axis 1", yTitle: "Axis 2",
            xMinimum: -5, xMaximum: 5, yMinimum: -5, yMaximum: 5, series: [series], helperPositions: 16 } };
    assert.equal(validNativeScatter(plot.scatter), true);
    const backing = nativeBacking(plot, 12, 4, { tables: [] });
    assert.deepEqual(backing.values, [
        ["Rows — Axis 1", "Rows — Axis 2", "Point label", "Point key"],
        [1, -3, "=Text", "r:12"], [-2, 4, "=Text", "r:18"], ["Axis 1 and Axis 2", "", "", ""]
    ]);
    assert.deepEqual(backing.sources[0], {
        x: { startRow: 13, endRow: 14, startColumn: 4, endColumn: 4 },
        y: { startRow: 13, endRow: 14, startColumn: 5, endColumn: 5 },
        label: { startRow: 13, endRow: 14, startColumn: 6, endColumn: 6 }
    });
    const labels = [{}, {}];
    const native = { points: { getItemAt: index => ({ dataLabel: labels[index] }) } };
    assert.equal(configureWorksheetNativePointLabels({ backing, series: [{ native, spec: series }] }, "O'Brien"), true);
    assert.equal(native.hasDataLabels, true);
    assert.deepEqual(labels.map(label => label.formula), ["='O''Brien'!$F$13", "='O''Brien'!$F$14"]);
    assert.equal(validNativeScatter({ ...plot.scatter, series: [{ ...series, pointKeys: ["r:12", "r:12"] }] }), false);
    assert.equal(nativeBacking({ ...plot, scatter: { ...plot.scatter, helperPositions: 15 } }, 12, 4, { tables: [] }), null);
});

test("contribution chart binds the label and measure columns and retains category keys", () => {
    const scatter = { xTitle: "Category", yTitle: "Contribution", xMinimum: .5, xMaximum: 2.5,
        yMinimum: 0, yMaximum: 1, helperPositions: 12,
        columns: { labels: ["A:No", "B:No"], pointKeys: ["v1:0", "v2:0"], type: "ColumnClustered", gapWidth: 50, overlap: 0, mirror: false },
        series: [{ name: "Axis 1", x: [1, 2], y: [.25, .75], color: "#112233", connect: false, markers: false, dashed: false }] };
    assert.equal(validNativeScatter(scatter), true);
    const backing = nativeBacking({ scatter, description: "Category contributions", renderer: "office.columns" }, 12, 4, { tables: [] });
    assert.deepEqual(backing.values, [
        ["Category", "Axis 1", "Point key"], ["A:No", .25, "v1:0"], ["B:No", .75, "v2:0"], ["Category contributions", "", ""]
    ]);
    assert.equal(backing.sources[0].x.startColumn, 4);
    assert.equal(backing.sources[0].y.startColumn, 5);
});
