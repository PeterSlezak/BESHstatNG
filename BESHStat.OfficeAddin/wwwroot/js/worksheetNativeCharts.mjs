import { worksheetArea } from "./worksheetPlotLayout.mjs";

const bounded = (value, length) => typeof value === "string" && value.length <= length && !/[\u0000-\u001f\u007f]/.test(value);
const finiteAxis = (low, high) => Number.isFinite(low) && Number.isFinite(high) && low < high && Number.isFinite(high - low);
const excelNumber = value => Number.isFinite(value) && (value === 0 || Math.abs(value) >= 2.2250738585072e-308);
export function validNativeScatter(scatter) {
    if (scatter == null) return true;
    return bounded(scatter.xTitle, 256) && bounded(scatter.yTitle, 256) &&
        finiteAxis(scatter.xMinimum, scatter.xMaximum) && finiteAxis(scatter.yMinimum, scatter.yMaximum) &&
        Array.isArray(scatter.series) && scatter.series.length > 0 && scatter.series.length <= 24 &&
        scatter.series.reduce((count, series) => count + (series?.x?.length ?? 0), 0) <= 5000 &&
        scatter.series.every(series => series && bounded(series.name, 255) && /^#[0-9A-F]{6}$/i.test(series.color) &&
            typeof series.connect === "boolean" && typeof series.markers === "boolean" &&
            typeof series.dashed === "boolean" && (series.markers || series.connect) &&
            Array.isArray(series.x) && Array.isArray(series.y) && series.x.length && series.x.length === series.y.length &&
            series.x.every(x => excelNumber(x) && x >= scatter.xMinimum && x <= scatter.xMaximum) &&
            series.y.every(y => excelNumber(y) && y >= scatter.yMinimum && y <= scatter.yMaximum));
}

export function canWriteNativeChart(scope, sheet, plot) {
    return plot.placement != null && plot.scatter && validNativeScatter(plot.scatter) &&
        scope.Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.15") === true &&
        typeof sheet.charts?.add === "function";
}

function regressionReferences(plan, plot, series) {
    const table = plan.tables.find(item => item.artifactId === "table-regression-diagnostic-rows");
    const headers = {
        "plot-regression-observed-fitted": ["Fitted response", "Observed response"],
        "plot-regression-residual-fitted": ["Fitted response", "Response residual"],
        "plot-regression-influence": ["Leverage", "Cook distance"],
        "plot-regression-probability": ["Source row", "Class probability | " + series.name]
    }[plot.artifactId];
    if (!table || !headers || !series.markers || series.connect || table.rowCount !== series.x.length + 1) return null;
    const linked = [series.x, series.y].map((points, dimension) => {
        const index = table.cells.slice(0, table.columnCount).findIndex(cell =>
            cell.role === "TopColumnHeader" && cell.value.kind === "text" && cell.value.textValue === headers[dimension]);
        if (index < 0 || !points.every((point, row) => {
            const value = table.cells[(row + 1) * table.columnCount + index].value;
            return value.kind === "number" && value.numberValue === point;
        })) return null;
        const column = table.bounds.startColumn + index;
        return { startRow: table.bounds.startRow + 1, endRow: table.bounds.endRow, startColumn: column, endColumn: column };
    });
    return linked.every(Boolean) ? { x: linked[0], y: linked[1] } : null;
}

// Each series has two explicit source ranges. A regression series links to the
// corresponding statistical table only when every plotted pair matches its row in that table.
// The inspected backing block contains the remaining series and their ragged blanks.
export function nativeBacking(plot, row, column, plan) {
    const scatter = plot.scatter;
    const sources = scatter.series.map(series => regressionReferences(plan, plot, series));
    const unlinked = scatter.series.filter((_, index) => !sources[index]);
    if (!unlinked.length) return { bounds: null, values: null, sources };
    const rows = 1 + Math.max(...unlinked.map(series => series.x.length));
    const bounds = { startRow: row, endRow: row + rows - 1, startColumn: column, endColumn: column + 2 * unlinked.length - 1 };
    if (bounds.endRow > 1048576 || bounds.endColumn > 16384 || rows * unlinked.length * 2 > 10000) return null;
    const values = Array.from({ length: rows }, (_, r) => unlinked.flatMap(series => r === 0
        ? [`${series.name} — ${scatter.xTitle}`, `${series.name} — ${scatter.yTitle}`]
        : [series.x[r - 1] ?? "", series.y[r - 1] ?? ""]));
    let unlinkedColumn = column;
    for (let index = 0; index < sources.length; index++) {
        if (sources[index]) continue;
        const x = { startRow: row + 1, endRow: row + scatter.series[index].x.length,
            startColumn: unlinkedColumn, endColumn: unlinkedColumn };
        const y = { ...x, startColumn: unlinkedColumn + 1, endColumn: unlinkedColumn + 1 };
        sources[index] = { x, y };
        unlinkedColumn += 2;
    }
    return { bounds, values, sources };
}

export function createWorksheetNativeChart(sheet, plot, backing, name, geometry) {
    const { bounds, values } = backing;
    const backingRange = bounds ? sheet.getRange(worksheetArea(bounds)) : null;
    if (backingRange) {
        backingRange.values = values.map((row, index) => index ? row : row.map(header => "'" + header));
        backingRange.numberFormat = values.map(row => row.map(() => "General"));
    }
    const { x, y } = backing.sources[0];
    const first = { ...x, startColumn: Math.min(x.startColumn, y.startColumn), endColumn: Math.max(x.endColumn, y.endColumn) };
    const chart = sheet.charts.add("XYScatter", sheet.getRange(worksheetArea(first)), "Columns");
    chart.name = name;
    chart.title.text = plot.caption;
    chart.title.visible = true;
    chart.legend.visible = plot.scatter.series.length > 1;
    chart.plotVisibleOnly = false;
    chart.displayBlanksAs = "NotPlotted";
    Object.assign(chart, geometry);
    chart.series.load("items");
    return { chart, backingRange, plot, backing };
}

export function configureWorksheetNativeChart(sheet, artifact) {
    const { chart, plot, backing } = artifact;
    const { scatter } = plot;
    for (const generated of chart.series.items) generated.delete();
    artifact.series = scatter.series.map((series, index) => {
        const native = chart.series.add(series.name, index);
        const { x, y } = backing.sources[index];
        native.setXAxisValues(sheet.getRange(worksheetArea(x)));
        native.setValues(sheet.getRange(worksheetArea(y)));
        native.chartType = series.connect ? (series.markers ? "XYScatterLines" : "XYScatterLinesNoMarkers") : "XYScatter";
        native.markerStyle = series.markers ? ["Circle", "Square", "Triangle"][index % 3] : "None";
        if (series.markers) {
            native.markerForegroundColor = series.color;
            native.markerBackgroundColor = series.color;
        }
        native.format.line.color = series.color;
        native.format.line.lineStyle = series.connect ? (series.dashed ? "Dash" : "Continuous") : "None";
        native.smooth = false;
        return { native, spec: series, xRange: x, yRange: y };
    });
    artifact.axes = [
        { native: chart.axes.categoryAxis, title: scatter.xTitle, minimum: scatter.xMinimum, maximum: scatter.xMaximum, major: scatter.xMajor },
        { native: chart.axes.valueAxis, title: scatter.yTitle, minimum: scatter.yMinimum, maximum: scatter.yMaximum, major: scatter.yMajor }
    ];
    for (const { native, title, minimum, maximum, major } of artifact.axes) {
        native.title.text = title;
        native.title.visible = title.length > 0;
        native.minimum = minimum;
        native.maximum = maximum;
        if (Number.isFinite(major) && major > 0) native.majorUnit = major;
    }
    if (scatter.hideY) chart.axes.valueAxis.visible = false;
}

export function loadWorksheetNativeChart(artifact, geometryProperties) {
    const { chart, backingRange, series, axes } = artifact;
    chart.load(`${geometryProperties},id,name,chartType`);
    chart.title.load("text");
    chart.series.load("count");
    backingRange?.load("values");
    for (const entry of series) {
        entry.native.load("name,chartType");
        entry.x = entry.native.getDimensionValues("XValues");
        entry.y = entry.native.getDimensionValues("YValues");
        entry.xSource = entry.native.getDimensionDataSourceString("XValues");
        entry.ySource = entry.native.getDimensionDataSourceString("YValues");
    }
    for (const { native } of axes) {
        native.load("minimum,maximum,majorUnit");
        native.title.load("text");
    }
}

export function verifyWorksheetNativeChart(artifact, sameNumber, worksheetName) {
    const { chart, plot, backing, backingRange, axes, series } = artifact;
    const compareData = (actual, expected) => Array.isArray(actual) && actual.length === expected.length &&
        expected.every((value, index) => {
            const text = actual[index];
            const parsed = typeof text === "number" ? text : typeof text === "string" && text.trim().length
                ? Number(text.includes(".") ? text : text.replace(",", ".")) : NaN;
            return sameNumber(parsed, value);
        });
    const sameSource = (actual, expected) => {
        if (typeof actual !== "string") return false;
        const divider = actual.lastIndexOf("!");
        if (divider < 0) return false;
        const sheetName = actual.slice(0, divider).replace(/^=/, "").replace(/^'(.*)'$/, "$1").replaceAll("''", "'");
        const address = actual.slice(divider + 1).replaceAll("$", "").toUpperCase();
        const expectedAddress = worksheetArea(expected);
        const [start, end] = expectedAddress.split(":");
        return sheetName === worksheetName && (address === expectedAddress || (start === end && address === start));
    };
    return chart.title.text === plot.caption && chart.series.count === series.length &&
        axes.every(({ native, title, minimum, maximum, major }) => native.title.text === title &&
            sameNumber(native.minimum, minimum) && sameNumber(native.maximum, maximum) &&
            (major == null || sameNumber(native.majorUnit, major))) &&
        series.every(({ native, spec, x, y, xRange, yRange, xSource, ySource }) => native.name === spec.name &&
            native.chartType === (spec.connect ? (spec.markers ? "XYScatterLines" : "XYScatterLinesNoMarkers") : "XYScatter") &&
            compareData(x.value, spec.x) && compareData(y.value, spec.y) &&
            sameSource(xSource.value, xRange) && sameSource(ySource.value, yRange)) &&
        (!backingRange || (Array.isArray(backingRange.values) && backingRange.values.length === backing.values.length &&
        backing.values.every((row, r) => Array.isArray(backingRange.values[r]) && backingRange.values[r].length === row.length &&
            row.every((cell, c) => typeof cell === "number" ? sameNumber(backingRange.values[r][c], cell) : backingRange.values[r][c] === cell))));
}
