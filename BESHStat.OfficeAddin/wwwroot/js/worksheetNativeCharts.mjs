import { worksheetArea } from "./worksheetPlotLayout.mjs";

const bounded = (value, length) => typeof value === "string" && value.length <= length && !/[\u0000-\u001f\u007f]/.test(value);
const chartText = (value, length) => bounded(value, length) && !/^[=+@-]/.test(value.trimStart());
const finiteAxis = (low, high) => Number.isFinite(low) && Number.isFinite(high) && low < high && Number.isFinite(high - low);
const excelNumber = value => Number.isFinite(value) && (value === 0 || Math.abs(value) >= 2.2250738585072e-308);
export function validNativeScatter(scatter) {
    if (scatter == null) return true;
    return chartText(scatter.xTitle, 256) && chartText(scatter.yTitle, 256) &&
        finiteAxis(scatter.xMinimum, scatter.xMaximum) && finiteAxis(scatter.yMinimum, scatter.yMaximum) &&
        Array.isArray(scatter.series) && scatter.series.length > 0 && scatter.series.length <= 24 &&
        scatter.series.reduce((count, series) => count + (series?.x?.length ?? 0), 0) <= 5000 &&
        scatter.series.every(series => series && chartText(series.name, 255) && /^#[0-9A-F]{6}$/i.test(series.color) &&
            typeof series.connect === "boolean" && typeof series.markers === "boolean" &&
            typeof series.dashed === "boolean" && (series.markers || series.connect) &&
            (series.weight == null || Number.isFinite(series.weight) && series.weight > 0 && series.weight <= 3) &&
            Array.isArray(series.x) && Array.isArray(series.y) && series.x.length && series.x.length === series.y.length &&
            (series.provenance == null || Array.isArray(series.provenance) &&
                series.provenance.length === series.x.length && series.provenance.every(value => bounded(value, 256))) &&
            series.x.every(x => excelNumber(x) && x >= scatter.xMinimum && x <= scatter.xMaximum) &&
            series.y.every(y => excelNumber(y) && y >= scatter.yMinimum && y <= scatter.yMaximum));
}

export function worksheetChartProbe(scope, sheet) {
    const office = scope.Office, context = office?.context;
    const platform = context?.platform;
    const excel = context?.host === (office?.HostType?.Excel ?? "Excel");
    const supported = version => context?.requirements?.isSetSupported?.("ExcelApi", version) === true;
    const shapeSupport = excel && typeof platform === "string" && supported("1.9") &&
        typeof sheet?.shapes?.load === "function" && typeof sheet?.charts?.load === "function";
    let image = false;
    if (shapeSupport && typeof sheet.shapes.addImage === "function" && scope.DOMParser && scope.Image) {
        try { image = Boolean(scope.document?.createElement("canvas")?.getContext("2d")); }
        catch { /* No local raster surface. */ }
    }
    return { code: "workbook.ok", platform: platform ?? "", image,
        native: shapeSupport && supported("1.7") && supported("1.15") && typeof sheet.charts.add === "function",
        legendEntries: shapeSupport && supported("1.7") };
}

export function canWriteNativeChart(scope, sheet, plot) {
    if (plot.legacyImageOnly === true) return false;
    if (plot.renderer === "office.xy" || plot.artifactScoped && plot.renderer == null)
        return worksheetChartProbe(scope, sheet).native && plot.scatter && validNativeScatter(plot.scatter) &&
            (plot.scatter.displayTitle === false || chartText(plot.caption, 256));
    if (plot.renderer != null) return false;
    return plot.placement != null && plot.scatter && validNativeScatter(plot.scatter) && chartText(plot.caption, 256) &&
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
    const portable = plot.renderer === "office.xy";
    const rows = (portable ? 2 : 1) + Math.max(...unlinked.map(series => series.x.length));
    const cols = unlinked.reduce((count, series) => count + (series.provenance ? 3 : 2), 0);
    const bounds = { startRow: row, endRow: row + rows - 1, startColumn: column, endColumn: column + cols - 1 };
    if (bounds.endRow > 1048576 || bounds.endColumn > 16384 || rows * cols > 10000) return null;
    const values = Array.from({ length: rows }, (_, r) => unlinked.flatMap(series => {
        const pair = r === 0 ? [`${series.name} — ${scatter.xTitle}`, `${series.name} — ${scatter.yTitle}`]
            : [series.x[r - 1] ?? "", series.y[r - 1] ?? ""];
        if (series.provenance) pair.push(r === 0 ? plot.provenanceTitle : series.provenance[r - 1] ?? "");
        return pair;
    }));
    if (portable) {
        if (rows * cols !== scatter.helperPositions || values.some(row => row.some(cell => cell == null)) ||
            values.reduce((total, row) => total + row.reduce((sum, cell) =>
                sum + (typeof cell === "string" ? cell.length : 0), 0), 0) > 60000) return null;
        // A worksheet-readable description also works on hosts without Chart alt-text members.
        values.at(-1)[0] = plot.description;
    }
    let unlinkedColumn = column;
    for (let index = 0; index < sources.length; index++) {
        if (sources[index]) continue;
        const x = { startRow: row + 1, endRow: row + scatter.series[index].x.length,
            startColumn: unlinkedColumn, endColumn: unlinkedColumn };
        const y = { ...x, startColumn: unlinkedColumn + 1, endColumn: unlinkedColumn + 1 };
        sources[index] = { x, y };
        unlinkedColumn += scatter.series[index].provenance ? 3 : 2;
    }
    return { bounds, values, sources };
}

export function writeWorksheetChartBacking(sheet, backing, portable) {
    const { bounds, values } = backing;
    const backingRange = bounds ? sheet.getRange(worksheetArea(bounds)) : null;
    if (backingRange) {
        backingRange.values = values.map(row => row.map(cell => typeof cell === "string" && cell !== "" ? "'" + cell : cell));
        if (!portable) backingRange.numberFormat = values.map(row => row.map(() => "General"));
    }
    return backingRange;
}

export function createWorksheetNativeChart(sheet, plot, backing, name, geometry, alreadyWritten, record) {
    const backingRange = alreadyWritten ?? writeWorksheetChartBacking(sheet, backing, false);
    const { x, y } = backing.sources[0];
    const first = { ...x, startColumn: Math.min(x.startColumn, y.startColumn), endColumn: Math.max(x.endColumn, y.endColumn) };
    const chart = sheet.charts.add("XYScatter", sheet.getRange(worksheetArea(first)), "Columns");
    record?.(chart);
    chart.name = name;
    if (plot.scatter.displayTitle !== false) chart.title.text = plot.caption;
    chart.title.visible = plot.scatter.displayTitle ?? true;
    chart.legend.visible = plot.scatter.showLegend ?? plot.scatter.series.length > 1;
    chart.plotVisibleOnly = false;
    chart.displayBlanksAs = "NotPlotted";
    Object.assign(chart, geometry);
    chart.series.load("items");
    return { chart, backingRange, plot, backing };
}

const seriesType = series => series.connect ? (series.markers ? "XYScatterLines" : "XYScatterLinesNoMarkers") : "XYScatter";
const lineStyle = series => series.connect ? (series.dashed ? "Dash" : "Continuous") : "None";
const markerStyle = (series, plot, index) => !series.markers ? "None" : series.plus ? "Plus"
    : plot.renderer ? "Circle" : ["Circle", "Square", "Triangle"][index % 3];

export function configureWorksheetNativeChart(sheet, artifact) {
    const { chart, plot, backing } = artifact;
    const { scatter } = plot;
    if (typeof chart.series.add !== "function" || !Array.isArray(chart.series.items) ||
        chart.series.items.some(series => typeof series.delete !== "function")) throw new TypeError("Chart series API unavailable.");
    for (const generated of chart.series.items) generated.delete();
    artifact.series = scatter.series.map((series, index) => {
        const native = chart.series.add(series.name, index);
        const { x, y } = backing.sources[index];
        if (typeof native.setXAxisValues !== "function" || typeof native.setValues !== "function")
            throw new TypeError("Chart range binding unavailable.");
        native.chartType = seriesType(series);
        native.setXAxisValues(sheet.getRange(worksheetArea(x)));
        native.setValues(sheet.getRange(worksheetArea(y)));
        native.markerStyle = markerStyle(series, plot, index);
        if (series.markers) {
            native.markerForegroundColor = series.color;
            native.markerBackgroundColor = series.color;
        }
        native.format.line.color = series.color;
        native.format.line.lineStyle = lineStyle(series);
        if (series.weight != null && series.connect) native.format.line.weight = series.weight;
        if (series.plus) native.markerSize = 5;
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

export function configureWorksheetChartLegend(artifact) {
    if (artifact.plot.renderer !== "office.xy" || !artifact.plot.scatter.showLegend ||
        artifact.series.every(entry => entry.spec.legend)) return false;
    const entries = artifact.chart.legend.legendEntries;
    if (typeof entries?.getItemAt !== "function") throw new TypeError("Chart legend entry API unavailable.");
    artifact.legendEntries = artifact.series.map(({ spec }, index) => {
        const entry = entries.getItemAt(index);
        entry.visible = spec.legend;
        return entry;
    });
    return true;
}

export function loadWorksheetNativeChart(artifact, geometryProperties) {
    const { chart, backingRange, series, axes } = artifact;
    chart.load(`${geometryProperties},id,name,chartType`);
    chart.title.load("text");
    chart.series.load("count");
    if (plotIsPortable(artifact)) {
        chart.series.load("items/name,items/chartType");
        chart.title.load("visible");
        chart.legend.load("visible");
        artifact.legendEntries?.forEach(entry => entry.load("visible"));
    }
    backingRange?.load("values");
    for (const entry of series) {
        entry.native.load("name,chartType");
        if (typeof entry.native.getDimensionValues !== "function" ||
            typeof entry.native.getDimensionDataSourceString !== "function")
            throw new TypeError("Chart range readback unavailable.");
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

const plotIsPortable = artifact => artifact.plot.renderer === "office.xy";

function sameSource(actual, expected, worksheetName) {
    if (typeof actual !== "string") return false;
    const divider = actual.lastIndexOf("!");
    if (divider < 0) return false;
    const sheetName = actual.slice(0, divider).replace(/^=/, "").replace(/^'(.*)'$/, "$1").replaceAll("''", "'");
    const address = actual.slice(divider + 1).replaceAll("$", "").toUpperCase();
    const expectedAddress = worksheetArea(expected);
    const [start, end] = expectedAddress.split(":");
    return sheetName === worksheetName && (address === expectedAddress || (start === end && address === start));
}

// Cleanup may use a snapshot only once it proves our intended chart and linked ranges.
export function ownsWorksheetNativeState(artifact, state, worksheetName) {
    if (!state) return false;
    const { plot, axes, series } = artifact;
    const [type, visibleOnly, blanks, title, displayTitle, showLegend, , , legends, axesState, seriesState] = state;
    const isTitled = plot.scatter.displayTitle ?? true;
    const near = (a, b) => Number.isFinite(a) && Math.abs(a - b) <= 1e-10 * Math.max(Math.abs(b), Number.MIN_VALUE);
    const colorMatches = (a, b) => a?.toLowerCase() === b.toLowerCase();
    return type === "XYScatter" && visibleOnly === false && blanks === "NotPlotted" &&
        displayTitle === isTitled && (!isTitled || title === plot.caption) &&
        showLegend === (plot.scatter.showLegend ?? series.length > 1) &&
        (!artifact.legendEntries || legends.length === series.length &&
            legends.every((visible, i) => visible === series[i].spec.legend)) &&
        axesState.every(([min, max, unit, visible, name, showTitle], i) => {
            const axis = axes[i];
            return near(min, axis.minimum) && near(max, axis.maximum) && (axis.major == null || near(unit, axis.major)) &&
                name === axis.title && showTitle === (axis.title.length > 0) && visible === !(i === 1 && plot.scatter.hideY === true);
        }) &&
        seriesState.length === series.length &&
        seriesState.every(([name, type, marker, fg, bg, size, smooth, color, line, weight, x, y], i) => {
            const { spec, xRange, yRange } = series[i];
            return name === spec.name && type === seriesType(spec) && marker === markerStyle(spec, plot, i) &&
                smooth === false && colorMatches(color, spec.color) && line === lineStyle(spec) &&
                (!spec.markers || colorMatches(fg, spec.color) && colorMatches(bg, spec.color) && (!spec.plus || size === 5)) &&
                (!spec.connect || spec.weight == null || near(weight, spec.weight)) &&
                sameSource(x, xRange, worksheetName) && sameSource(y, yRange, worksheetName);
        });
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
    return (plot.scatter.displayTitle === false || chart.title.text === plot.caption) && chart.series.count === series.length &&
        (!plotIsPortable(artifact) || chart.title.visible === plot.scatter.displayTitle &&
            chart.legend.visible === plot.scatter.showLegend &&
            chart.series.items.every((native, i) => native.name === series[i].spec.name &&
                native.chartType === seriesType(series[i].spec)) &&
            (!artifact.legendEntries || artifact.legendEntries.every((entry, i) => entry.visible === series[i].spec.legend))) &&
        axes.every(({ native, title, minimum, maximum, major }) => native.title.text === title &&
            sameNumber(native.minimum, minimum) && sameNumber(native.maximum, maximum) &&
            (major == null || sameNumber(native.majorUnit, major))) &&
        series.every(({ native, spec, x, y, xRange, yRange, xSource, ySource }) => native.name === spec.name &&
            native.chartType === seriesType(spec) &&
            compareData(x.value, spec.x) && compareData(y.value, spec.y) &&
            sameSource(xSource.value, xRange, worksheetName) && sameSource(ySource.value, yRange, worksheetName)) &&
        (!backingRange || (Array.isArray(backingRange.values) && backingRange.values.length === backing.values.length &&
        backing.values.every((row, r) => Array.isArray(backingRange.values[r]) && backingRange.values[r].length === row.length &&
            row.every((cell, c) => typeof cell === "number" ? sameNumber(backingRange.values[r][c], cell) : backingRange.values[r][c] === cell))));
}
