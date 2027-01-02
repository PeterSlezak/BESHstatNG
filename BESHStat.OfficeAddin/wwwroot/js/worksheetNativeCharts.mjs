import { worksheetArea } from "./worksheetPlotLayout.mjs";

const bounded = (value, length) => typeof value === "string" && value.length <= length && !/[\u0000-\u001f\u007f]/.test(value);
const chartText = (value, length) => bounded(value, length) && !/^[=+@-]/.test(value.trimStart());
const finiteAxis = (low, high) => Number.isFinite(low) && Number.isFinite(high) && low < high && Number.isFinite(high - low);
const excelNumber = value => Number.isFinite(value) && (value === 0 || Math.abs(value) >= 2.2250738585072e-308);
const unavailableLayout = error => ["ApiNotFound", "NotImplemented", "NotSupported", "InvalidArgument"].includes(error?.code);
export const isPortableNative = plot => plot.renderer === "office.xy" || plot.renderer === "office.columns";
export const isCorrespondenceMap = plot => plot.renderer === "office.xy" && ["ca-map", "mca-map"].includes(plot.artifactId);
export const usesEqualPlotUnits = plot => isCorrespondenceMap(plot) ||
    plot.renderer === "office.xy" && ["pca-scores", "pca-loadings", "pca-biplot", "pcoa-map", "pcoa-shepard", "factor-loadings"].includes(plot.artifactId);
const dendrogramOrientation = plot => /^hierarchical-dendrogram-(top|bottom|left|right)$/.exec(plot?.artifactId ?? "")?.[1];
const dendrogramLabelPosition = { top: "Below", bottom: "Above", left: "Right", right: "Left" };
const dendrogramHeightAxis = (orientation, index) => index === (orientation === "left" || orientation === "right" ? 0 : 1);
const dendrogramHeightFormat = (scatter, index) => {
    const height = index === 0 ? "x" : "y";
    if (scatter.series.every(series => series[height].every(value => value === 0))) return ";;0";
    const extent = Math.max(Math.abs(scatter[height + "Minimum"]), Math.abs(scatter[height + "Maximum"]));
    return extent < .001 || extent >= 1000000 ? "0.###E+00;0.###E+00;0" : "0.###;0.###;0";
};
export const isDendrogram = plot => Boolean(dendrogramOrientation(plot));
const correspondenceContribution = plot => plot.renderer === "office.columns" &&
    /^(ca-(row|column)|mca-category)-contribution-[12]$/.test(plot.artifactId);
const categoryDimension = plot => plot.scatter.columns ? "Categories" : "XValues";
const valueDimension = plot => plot.scatter.columns ? "Values" : "YValues";
const valueAxisFormat = "0.##;0.##;0";
const chartType = plot => plot.scatter.columns?.type ?? "XYScatter";
const jitterPlot = plot => plot.artifactId === "plot-jitter-plot";
const jitterAxisIndex = scatter => scatter.jitterGroupAxis === "x" ? 0 : 1;
const jitterAxisFormat = scatter => `[<1]"";[>${scatter.series.length}]"";0`;

function validJitter(scatter) {
    if (scatter.jitterGroupAxis == null && scatter.jitterMarkerSize == null) return true;
    if (!["x", "y"].includes(scatter.jitterGroupAxis) || !Number.isInteger(scatter.jitterMarkerSize) ||
        scatter.jitterMarkerSize < 2 || scatter.jitterMarkerSize > 12 || !Array.isArray(scatter.series)) return false;
    const axis = scatter.jitterGroupAxis;
    return !scatter.columns && !scatter.hideY && scatter.showLegend === true && scatter.helperPositions === 0 &&
        scatter[axis + "Minimum"] === 0 && scatter[axis + "Maximum"] === scatter.series.length + 1 &&
        scatter[axis + "Major"] === 1 && scatter.series.every((series, index) =>
            series?.markers && !series.connect && !series.plus && !series.diamond && series.legend === true &&
            typeof series.name === "string" && series.name.startsWith(`${index + 1} | `) &&
            Array.isArray(series[axis]) && series[axis].every(value => Math.abs(value - (index + 1)) <= .45000000000001));
}
const plottedSeriesType = (plot, series) => plot.scatter.columns?.type ?? seriesType(series);
const helperWidth = series => 2 + Number(Boolean(series.provenance)) + Number(Boolean(series.pointKeys));
const validPointKeys = (keys, length) => Array.isArray(keys) && keys.length === length &&
    keys.every(key => bounded(key, 256) && key.length > 0) && new Set(keys).size === length;

function validColumns(scatter) {
    const { labels, type, gapWidth, overlap, mirror, pointKeys } = scatter.columns;
    return Array.isArray(labels) && labels.length > 0 && labels.length <= 5000 && labels.every(label => bounded(label, 256) && label.length) &&
        (pointKeys == null || validPointKeys(pointKeys, labels.length)) &&
        ["ColumnClustered", "ColumnStacked", "BarClustered"].includes(type) &&
        [0, 30, 50].includes(gapWidth) && [0, 100].includes(overlap) && typeof mirror === "boolean" &&
        (type !== "BarClustered" || mirror) && (type !== "ColumnStacked" || overlap === 100) &&
        (!mirror || overlap === 100 && scatter.yMinimum === -scatter.yMaximum) &&
        scatter.xMinimum === .5 && scatter.xMaximum === labels.length + .5;
}

export function validNativeScatter(scatter, artifactId) {
    if (scatter == null) return true;
    return validJitter(scatter) && (scatter.columns == null || typeof scatter.columns === "object" && validColumns(scatter)) && chartText(scatter.xTitle, 256) && chartText(scatter.yTitle, 256) &&
        finiteAxis(scatter.xMinimum, scatter.xMaximum) && finiteAxis(scatter.yMinimum, scatter.yMaximum) &&
        [scatter.automaticXRange, scatter.automaticYRange].every(flag => flag == null || typeof flag === "boolean") &&
        (scatter.horizontalGridlines == null && scatter.verticalGridlines == null ||
            !scatter.columns && typeof scatter.horizontalGridlines === "boolean" && typeof scatter.verticalGridlines === "boolean") &&
        Array.isArray(scatter.series) && scatter.series.length > 0 && scatter.series.length <= (artifactId === "pcoa-map" && !scatter.columns ? 48 : 24) &&
        scatter.series.reduce((count, series) => count + (series?.x?.length ?? 0), 0) <= 5000 &&
        scatter.series.every(series => series && chartText(series.name, 255) && /^#[0-9A-F]{6}$/i.test(series.color) &&
            typeof series.connect === "boolean" && typeof series.markers === "boolean" &&
            typeof series.dashed === "boolean" &&
            (series.diamond == null || typeof series.diamond === "boolean" && (!series.diamond || !scatter.columns && series.markers && !series.plus)) &&
            (scatter.columns ? !series.markers && !series.connect && !series.dashed && !series.provenance &&
                series.x?.length === scatter.columns.labels.length && series.x.every((x, i) => x === i + 1)
                : series.markers || series.connect) &&
            (series.weight == null || Number.isFinite(series.weight) && series.weight > 0 && series.weight <= 3) &&
            Array.isArray(series.x) && Array.isArray(series.y) && series.x.length && series.x.length === series.y.length &&
            (series.provenance == null || Array.isArray(series.provenance) &&
                series.provenance.length === series.x.length && series.provenance.every(value => bounded(value, 256))) &&
            (series.pointKeys == null || !scatter.columns && !series.connect && series.markers && series.provenance &&
                validPointKeys(series.pointKeys, series.x.length)) &&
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
    const native = shapeSupport && supported("1.7") && supported("1.15") && typeof sheet.charts.add === "function";
    return { code: "workbook.ok", platform: platform ?? "", image, native,
        ...(native && supported("1.8") && typeof sheet.getRange === "function" ? { columns: true } : {}),
        legendEntries: shapeSupport && supported("1.7") };
}

export function canWriteNativeChart(scope, sheet, plot) {
    if (plot.legacyImageOnly === true) return false;
    if (isPortableNative(plot) || plot.artifactScoped && plot.renderer == null)
        return worksheetChartProbe(scope, sheet).native && plot.scatter && validNativeScatter(plot.scatter, plot.artifactId) &&
            (plot.renderer === "office.columns" ? plot.scatter.columns && worksheetChartProbe(scope, sheet).columns : !plot.scatter.columns) &&
            (jitterPlot(plot) === (plot.scatter.jitterGroupAxis != null)) &&
            (plot.scatter.displayTitle === false || chartText(plot.caption, 256));
    if (plot.renderer != null) return false;
    return plot.placement != null && plot.scatter && validNativeScatter(plot.scatter, plot.artifactId) && chartText(plot.caption, 256) &&
        scope.Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.15") === true &&
        typeof sheet.charts?.add === "function";
}

function regressionReferences(plan, plot, series) {
    const table = plan.tables.find(item => item.artifactId === "table-regression-diagnostic-rows");
    const headers = {
        "plot-regression-observed-fitted": ["Fitted response", "Observed response"],
        "plot-regression-residual-fitted": ["Fitted response", "Response residual"],
        "plot-regression-weighted-residual-fitted": ["Fitted response", "Weighted residual (√weight × response residual)"],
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
    return linked.every(Boolean) ? { x: linked[0], y: linked[1], tableArtifactId: table.artifactId } : null;
}

function compactXYBacking(plot, row, column) {
    const { scatter } = plot;
    const width = Math.max(...scatter.series.map(helperWidth));
    const rows = 1 + scatter.series.reduce((count, series) => count + 1 + series.x.length, 0);
    const bounds = { startRow: row, endRow: row + rows - 1, startColumn: column, endColumn: column + width - 1 };
    if (bounds.endRow > 1048576 || bounds.endColumn > 16384 || rows * width > 10000 || rows * width !== scatter.helperPositions)
        return null;

    const values = [], sources = [];
    for (const series of scatter.series) {
        const headers = [`${series.name} — ${scatter.xTitle}`, `${series.name} — ${scatter.yTitle}`];
        if (series.provenance) headers.push(plot.provenanceTitle);
        if (series.pointKeys) headers.push("Point key");
        while (headers.length < width) headers.push("");
        values.push(headers);
        const first = row + values.length;
        const x = { startRow: first, endRow: first + series.x.length - 1, startColumn: column, endColumn: column };
        const y = { ...x, startColumn: column + 1, endColumn: column + 1 };
        const label = series.pointKeys ? { ...x, startColumn: column + 2, endColumn: column + 2 } : null;
        sources.push(label ? { x, y, label } : { x, y });
        for (let point = 0; point < series.x.length; point++) {
            const valuesAtPoint = [series.x[point], series.y[point]];
            if (series.provenance) valuesAtPoint.push(series.provenance[point]);
            if (series.pointKeys) valuesAtPoint.push(series.pointKeys[point]);
            while (valuesAtPoint.length < width) valuesAtPoint.push("");
            values.push(valuesAtPoint);
        }
    }
    values.push([plot.description, ...Array(width - 1).fill("")]);
    if (values.reduce((sum, line) => sum + line.reduce((n, value) =>
        n + (typeof value === "string" ? value.length : 0), 0), 0) > 60000) return null;
    return { bounds, values, sources };
}

function biplotEndpointLinks(scatter, sources, bounds) {
    const rays = scatter.series.flatMap((series, index) => series.seriesId === "loading-vectors" ? [index] : []);
    const tips = scatter.series.flatMap((series, index) => series.seriesId === "loading-tips" ? [index] : []);
    if (rays.length === 0 || tips.length !== 1) return null;
    const tip = scatter.series[tips[0]], tipSource = sources[tips[0]];
    if (tip.connect || !tip.markers || tip.x.length !== rays.length || !tip.provenance) return null;

    // The managed projection emits one ray per retained loading in tip order.
    // Refuse inconsistent coordinates instead of connecting a tip to another variable.
    if (!rays.every((index, ordinal) => {
        const ray = scatter.series[index];
        return ray.connect && !ray.markers && ray.x.length === 2 && ray.x[0] === 0 && ray.y[0] === 0 &&
            ray.x[1] === tip.x[ordinal] && ray.y[1] === tip.y[ordinal];
    })) return null;

    return rays.flatMap((index, ordinal) => ["x", "y"].map(dimension => {
        const ray = sources[index][dimension];
        return {
            row: tipSource[dimension].startRow + ordinal - bounds.startRow,
            column: tipSource[dimension].startColumn - bounds.startColumn,
            source: { ...ray, startRow: ray.endRow }
        };
    }));
}

function dumbbellEndpointLinks(scatter, sources, bounds) {
    const connectors = scatter.series.flatMap((series, index) => series.connect ? [index] : []);
    if (connectors.length === 0) return [];
    const markerIndices = ["first", "second"].map(id =>
        scatter.series.flatMap((series, index) => series.seriesId === id ? [index] : []));
    if (markerIndices.some(indices => indices.length !== 1)) return null;
    const endpoints = markerIndices.map(([index]) => scatter.series[index]);
    if (endpoints.some(series => series.connect || !series.markers || series.x.length !== connectors.length))
        return null;

    // The marker helper cells are authoritative. Each connector position is a
    // formula that reads the corresponding marker position on this category row.
    const connectorIds = new Set();
    if (!connectors.every((index, ordinal) => {
        const line = scatter.series[index];
        if (!/^connector-[1-9][0-9]*$/.test(line.seriesId ?? "") || connectorIds.has(line.seriesId)) return false;
        connectorIds.add(line.seriesId);
        return !line.markers && line.x.length === 2 && line.y[0] === line.y[1] &&
            line.y[0] === connectors.length - ordinal && endpoints.every((series, side) =>
                line.x[side] === series.x[ordinal] && line.y[side] === series.y[ordinal]);
    })) return null;

    return connectors.flatMap((index, ordinal) => markerIndices.flatMap(([marker], side) => ["x", "y"].map(dimension => {
        const connector = sources[index][dimension];
        const endpoint = sources[marker][dimension];
        const endpointRow = endpoint.startRow + ordinal;
        return {
            row: connector.startRow + side - bounds.startRow,
            column: connector.startColumn - bounds.startColumn,
            source: { ...endpoint, startRow: endpointRow, endRow: endpointRow }
        };
    })));
}

function endpointFormula(source) {
    // All endpoints belong to this inspected helper block on the same worksheet.
    // A sheet qualifier is unnecessary, so a sheet name never enters formula text.
    const address = worksheetArea(source).split(":")[0];
    return address.replace(/^([A-Z]+)([0-9]+)$/, (_, col, row) => "=$" + col + "$" + row);
}

// Each series has two explicit source ranges. A regression series links to the
// corresponding statistical table only when every plotted pair matches its row in that table.
// The inspected backing block contains the remaining series and their ragged blanks.
export function nativeBacking(plot, row, column, plan) {
    const scatter = plot.scatter;
    if (jitterPlot(plot)) return jitterBacking(plot, plan);
    if (scatter.columns) {
        const { labels, pointKeys } = scatter.columns;
        const cols = 1 + scatter.series.length + Number(Boolean(pointKeys));
        const rows = labels.length + 2;
        const bounds = { startRow: row, endRow: row + rows - 1, startColumn: column, endColumn: column + cols - 1 };
        if (bounds.endRow > 1048576 || bounds.endColumn > 16384 || rows * cols > 10000 ||
            rows * cols !== scatter.helperPositions) return null;
        const values = [[scatter.xTitle, ...scatter.series.map(series => series.name)],
            ...labels.map((label, index) => [label, ...scatter.series.map(series => series.y[index])]),
            [plot.description, ...scatter.series.map(() => "")]];
        if (pointKeys) {
            values[0].push("Point key");
            pointKeys.forEach((key, index) => values[index + 1].push(key));
            values.at(-1).push("");
        }
        if (values.reduce((sum, line) => sum + line.reduce((n, value) =>
            n + (typeof value === "string" ? value.length : 0), 0), 0) > 60000) return null;
        const x = { startRow: row + 1, endRow: row + labels.length, startColumn: column, endColumn: column };
        const sources = scatter.series.map((_, index) => ({ x, y: { ...x, startColumn: column + index + 1, endColumn: column + index + 1 } }));
        return { bounds, values, sources };
    }
    const sources = scatter.series.map(series => regressionReferences(plan, plot, series));
    const unlinked = scatter.series.filter((_, index) => !sources[index]);
    if (!unlinked.length) return { bounds: null, values: null, sources };
    const portable = plot.renderer === "office.xy";
    const rows = (portable ? 2 : 1) + Math.max(...unlinked.map(series => series.x.length));
    const cols = unlinked.reduce((count, series) => count + helperWidth(series), 0);
    if ((isCorrespondenceMap(plot) || plot.artifactId === "pcoa-shepard") && rows * cols > 10000)
        return compactXYBacking(plot, row, column);
    const bounds = { startRow: row, endRow: row + rows - 1, startColumn: column, endColumn: column + cols - 1 };
    if (bounds.endRow > 1048576 || bounds.endColumn > 16384 || rows * cols > 10000) return null;
    const values = Array.from({ length: rows }, (_, r) => unlinked.flatMap(series => {
        const pair = r === 0 ? [`${series.name} — ${scatter.xTitle}`, `${series.name} — ${scatter.yTitle}`]
            : [series.x[r - 1] ?? "", series.y[r - 1] ?? ""];
        if (series.provenance) pair.push(r === 0 ? plot.provenanceTitle : series.provenance[r - 1] ?? "");
        if (series.pointKeys) pair.push(r === 0 ? "Point key" : series.pointKeys[r - 1] ?? "");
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
        const series = scatter.series[index];
        const label = series.pointKeys ? { ...x, startColumn: unlinkedColumn + 2, endColumn: unlinkedColumn + 2 } : null;
        sources[index] = label ? { x, y, label } : { x, y };
        unlinkedColumn += helperWidth(series);
    }
    if (portable && (plot.artifactId === "pca-biplot" || plot.artifactId === "plot-dumbbell-plot")) {
        const endpointLinks = plot.artifactId === "pca-biplot" ? biplotEndpointLinks(scatter, sources, bounds)
            : dumbbellEndpointLinks(scatter, sources, bounds);
        if (!endpointLinks || values.reduce((total, line) => total + line.reduce((n, value) =>
            n + (typeof value === "string" ? value.length : 0), 0), 0) +
            endpointLinks.reduce((n, link) => n + endpointFormula(link.source).length, 0) > 60000) return null;
        if (endpointLinks.length) return { bounds, values, sources, endpointLinks };
    }
    return { bounds, values, sources };
}

function jitterBacking(plot, plan) {
    const artifactId = "jitter-plot-points";
    const table = plan.tables.find(item => item.artifactId === artifactId);
    const groups = plan.tables.find(item => item.artifactId === "jitter-plot-groups");
    const { series } = plot.scatter;
    if (!table || !groups || table.columnCount !== 6 || groups.columnCount !== 3 ||
        groups.rowCount !== series.length + 1 ||
        table.rowCount !== 1 + series.reduce((count, item) => count + item.x.length, 0)) return null;

    let firstRow = 1;
    const sources = [];
    for (const [index, item] of series.entries()) {
        const groupId = groups.cells[(index + 1) * 3].value;
        const caption = groups.cells[(index + 1) * 3 + 1].value;
        const count = groups.cells[(index + 1) * 3 + 2].value;
        if (groupId.kind !== "number" || groupId.numberValue !== index + 1 ||
            caption.kind !== "text" || item.name !== `${index + 1} | ${caption.textValue}` ||
            count.kind !== "number" || count.numberValue !== item.x.length) return null;
        for (const [ordinal, x] of item.x.entries()) {
            const start = (firstRow + ordinal) * 6;
            const group = table.cells[start].value;
            const boundX = table.cells[start + 4].value, boundY = table.cells[start + 5].value;
            if (group.kind !== "text" || group.textValue !== caption.textValue ||
                boundX.kind !== "number" || boundX.numberValue !== x ||
                boundY.kind !== "number" || boundY.numberValue !== item.y[ordinal]) return null;
        }
        const startRow = table.bounds.startRow + firstRow;
        const endRow = startRow + item.x.length - 1;
        const column = table.bounds.startColumn + 4;
        sources.push({
            x: { startRow, endRow, startColumn: column, endColumn: column },
            y: { startRow, endRow, startColumn: column + 1, endColumn: column + 1 },
            tableArtifactId: artifactId
        });
        firstRow += item.x.length;
    }
    return { bounds: null, values: null, sources };
}

export function writeWorksheetChartBacking(sheet, backing, portable) {
    const { bounds, values } = backing;
    const backingRange = bounds ? sheet.getRange(worksheetArea(bounds)) : null;
    if (backingRange) {
        const grid = values.map(row => row.map(cell => typeof cell === "string" && cell !== "" ? "'" + cell : cell));
        for (const { row, column } of backing.endpointLinks ?? []) grid[row][column] = "";
        backingRange.values = grid;
        for (const { row, column, source } of backing.endpointLinks ?? []) {
            const target = { startRow: bounds.startRow + row, endRow: bounds.startRow + row,
                startColumn: bounds.startColumn + column, endColumn: bounds.startColumn + column };
            sheet.getRange(worksheetArea(target)).formulas = [[endpointFormula(source)]];
        }
        if (!portable) backingRange.numberFormat = values.map(row => row.map(() => "General"));
    }
    return backingRange;
}

export function createWorksheetNativeChart(sheet, plot, backing, name, geometry, alreadyWritten, record) {
    const backingRange = alreadyWritten ?? writeWorksheetChartBacking(sheet, backing, false);
    const { x, y } = backing.sources[0];
    const first = { ...x, startColumn: Math.min(x.startColumn, y.startColumn), endColumn: Math.max(x.endColumn, y.endColumn) };
    const seed = plot.scatter.columns ? { ...backing.bounds, endRow: backing.bounds.endRow - 1,
        endColumn: backing.sources.at(-1).y.endColumn } : first;
    const chart = sheet.charts.add(chartType(plot), sheet.getRange(worksheetArea(seed)), "Columns");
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
const markerStyle = (series, plot, index) => !series.markers || dendrogramOrientation(plot) && series.seriesId === "leaves" ? "None" : series.plus ? "Plus"
    : series.diamond ? "Diamond" : plot.renderer ? "Circle" : ["Circle", "Square", "Triangle"][index % 3];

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
        native.chartType = plottedSeriesType(plot, series);
        native.setXAxisValues(sheet.getRange(worksheetArea(x)));
        native.setValues(sheet.getRange(worksheetArea(y)));
        if (scatter.columns) {
            if (typeof native.format?.fill?.setSolidColor !== "function" || !("gapWidth" in native) ||
                !("overlap" in native)) throw new TypeError("Column series formatting unavailable.");
            native.gapWidth = scatter.columns.gapWidth;
            native.overlap = scatter.columns.overlap;
            native.format.fill.setSolidColor(series.color);
            if (correspondenceContribution(plot)) native.hasDataLabels = false;
            return { native, spec: series, xRange: x, yRange: y };
        }
        native.markerStyle = markerStyle(series, plot, index);
        if (series.markers) {
            native.markerForegroundColor = jitterPlot(plot) ? "#242424" : series.color;
            native.markerBackgroundColor = series.color;
        }
        native.format.line.color = series.color;
        native.format.line.lineStyle = lineStyle(series);
        if (series.weight != null && series.connect) native.format.line.weight = series.weight;
        if (series.plus) native.markerSize = 5;
        if (jitterPlot(plot)) {
            native.markerSize = scatter.jitterMarkerSize;
            native.hasDataLabels = false;
        }
        native.smooth = false;
        return { native, spec: series, xRange: x, yRange: y };
    });
    artifact.axes = [
        { native: chart.axes.categoryAxis, title: scatter.xTitle, minimum: scatter.xMinimum, maximum: scatter.xMaximum, major: scatter.xMajor, grid: scatter.verticalGridlines },
        { native: chart.axes.valueAxis, title: scatter.yTitle, minimum: scatter.yMinimum, maximum: scatter.yMaximum, major: scatter.yMajor, grid: scatter.horizontalGridlines }
    ];
    for (const [index, { native, title, minimum, maximum, major, grid }] of artifact.axes.entries()) {
        native.title.text = title;
        native.title.visible = title.length > 0;
        if (scatter.columns && index === 0) {
            if (typeof native.setCategoryNames !== "function" || !("categoryType" in native) ||
                !("tickLabelPosition" in native)) throw new TypeError("Category axis binding unavailable.");
            native.categoryType = "TextAxis";
            native.tickLabelPosition = "Low";
            native.setCategoryNames(sheet.getRange(worksheetArea(backing.sources[0].x)));
            continue;
        }
        const orientation = dendrogramOrientation(plot);
        if (orientation) {
            if (dendrogramHeightAxis(orientation, index)) {
                native.numberFormat = dendrogramHeightFormat(scatter, index);
                if (typeof native.setPositionAt === "function") native.setPositionAt(0);
            } else native.tickLabelPosition = "None";
        }
        if (scatter.columns?.mirror) {
            if (typeof native.setPositionAt !== "function" || !("numberFormat" in native))
                throw new TypeError("Mirrored value axis formatting unavailable.");
            native.setPositionAt(0);
            native.numberFormat = valueAxisFormat;
        }
        native.minimum = minimum;
        native.maximum = maximum;
        if (Number.isFinite(major) && major > 0) native.majorUnit = major;
        if (jitterPlot(plot)) {
            native.tickLabelPosition = "Low";
            if (index === jitterAxisIndex(scatter)) native.numberFormat = jitterAxisFormat(scatter);
        }
        if (grid != null) {
            if (typeof native.majorGridlines?.load !== "function" || !("visible" in native.majorGridlines))
                throw new TypeError("Chart gridline settings unavailable.");
            native.majorGridlines.visible = grid;
        }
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

export function configureWorksheetNativePointLabels(artifact, worksheetName) {
    let configured = false;
    for (const [index, entry] of artifact.series.entries()) {
        const range = artifact.backing.sources[index].label;
        if (!range) continue;
        const { native } = entry;
        if (typeof native.points?.getItemAt !== "function")
            throw new TypeError("Linked chart point labels unavailable.");
        const sheet = worksheetName.replaceAll("'", "''");
        native.hasDataLabels = true;
        entry.labels = entry.spec.provenance.map((_, point) => {
            const row = range.startRow + point;
            const bounds = { ...range, startRow: row, endRow: row };
            const address = worksheetArea(bounds).split(":")[0].replace(/^([A-Z]+)([0-9]+)$/, (_, col, row) => "$" + col + "$" + row);
            const label = native.points.getItemAt(point).dataLabel;
            label.formula = `='${sheet}'!${address}`;
            const orientation = dendrogramOrientation(artifact.plot);
            if (orientation) label.position = dendrogramLabelPosition[orientation];
            return { label, bounds };
        });
        configured = true;
    }
    return configured;
}

// Set aside a label band beyond the zero-height edge. Neither data axis
// acquires fictitious points or units to make room for text.
export async function fitWorksheetDendrogramPlotArea(context, chart, plot, checkSource) {
    const labels = plot.scatter.series.find(series => series.seriesId === "leaves")?.provenance;
    if (!labels?.length) return "no-point-labels";
    const area = chart.plotArea;
    if (typeof area?.load !== "function") return "unavailable";
    const properties = "insideLeft,insideTop,insideWidth,insideHeight";
    const supported = error => ["ApiNotFound", "NotImplemented", "NotSupported", "InvalidArgument"].includes(error?.code);
    try {
        area.load(properties);
        await context.sync();
        checkSource();
        const { insideLeft: left, insideTop: top, insideWidth: width, insideHeight: height } = area;
        if (![left, top, width, height, chart.width, chart.height].every(Number.isFinite) || width <= 0 || height <= 0)
            return "unavailable";
        const orientation = dendrogramOrientation(plot);
        const sideways = orientation === "left" || orientation === "right";
        const text = Math.max(...labels.map(label => Array.from(label).length));
        const needed = sideways ? Math.min(chart.width * .38, Math.max(26, 13 + 5.3 * text)) : 23;
        const space = orientation === "top" ? chart.height - top - height : orientation === "bottom" ? top
            : orientation === "left" ? chart.width - left - width : left;
        const inset = Math.max(0, needed - space);
        if (inset === 0) return "automatic";
        if ((sideways ? width : height) - inset < 48) return "unavailable";
        area.position = "Custom";
        area.insideLeft = left + (orientation === "right" ? inset : 0);
        area.insideTop = top + (orientation === "bottom" ? inset : 0);
        area.insideWidth = width - (sideways ? inset : 0);
        area.insideHeight = height - (sideways ? 0 : inset);
        area.load(properties);
        await context.sync();
        checkSource();
        const observed = orientation === "top" ? chart.height - area.insideTop - area.insideHeight
            : orientation === "bottom" ? area.insideTop
            : orientation === "left" ? chart.width - area.insideLeft - area.insideWidth : area.insideLeft;
        return Number.isFinite(observed) && observed + 2 >= needed ? "applied" : "unavailable";
    } catch (error) {
        if (supported(error)) return "unavailable";
        throw error;
    }
}

// Position and size are measured after the native titles, labels and legend have been bound.
// Series ranges, including the origin guides, continue to use the original axis bounds.
export async function fitWorksheetCorrespondencePlotArea(context, chart, scatter, checkSource) {
    const area = chart.plotArea;
    if (typeof area?.load !== "function") return "unavailable";
    const properties = "insideLeft,insideTop,insideWidth,insideHeight";
    const xSpan = scatter.xMaximum - scatter.xMinimum, ySpan = scatter.yMaximum - scatter.yMinimum;
    try {
        area.load(properties);
        await context.sync();
    } catch (error) {
        if (unavailableLayout(error)) return "unavailable";
        throw error;
    }
    checkSource();

    const { insideLeft: left, insideTop: top, insideWidth: width, insideHeight: height } = area;
    if (![left, top, width, height].every(Number.isFinite) || width <= 0 || height <= 0) return "unavailable";
    const units = Math.min(width / xSpan, height / ySpan);
    const targetWidth = Math.min(width, units * xSpan), targetHeight = Math.min(height, units * ySpan);
    if (Math.min(targetWidth, targetHeight) < 1) return "unavailable";
    try {
        area.position = "Custom";
        area.insideWidth = targetWidth;
        area.insideHeight = targetHeight;
        area.insideLeft = left + (width - targetWidth) / 2;
        area.insideTop = top + (height - targetHeight) / 2;
        area.load(properties);
        await context.sync();
    } catch (error) {
        if (unavailableLayout(error)) return "unavailable";
        throw error;
    }
    checkSource();
    const readWidth = area.insideWidth, readHeight = area.insideHeight;
    // Report the observed short-axis error in drawing points to tolerate host rounding.
    const difference = xSpan <= ySpan
        ? readWidth - readHeight * (xSpan / ySpan) : readHeight - readWidth * (ySpan / xSpan);
    return Number.isFinite(difference) && readWidth > 0 && readHeight > 0 && Math.abs(difference) <= 1
        ? "applied" : "clamped";
}

// Request display padding only for a PCA score axis with no scientific bounds.
// Compare the accepted axis properties before verifying the normal range links.
export async function fitWorksheetPcaScorePlotArea(context, artifact, checkSource) {
    const { chart, plot, axes } = artifact;
    const { scatter } = plot;
    const area = chart.plotArea;
    if (typeof area?.load !== "function") return "unavailable";

    try {
        area.load("insideWidth,insideHeight");
        await context.sync();
    } catch (error) {
        if (unavailableLayout(error)) return "unavailable";
        throw error;
    }
    checkSource();
    const { insideWidth: width, insideHeight: height } = area;
    if (![width, height].every(Number.isFinite) || width <= 0 || height <= 0) return "unavailable";

    const spans = axes.map(axis => axis.maximum - axis.minimum);
    const lengths = [width, height];
    const compression = Math.min(width / spans[0], height / spans[1]);
    const automatic = [scatter.automaticXRange === true, scatter.automaticYRange === true];
    const requested = axes.map(({ minimum, maximum, major }, index) => {
        const short = compression * spans[index] < Math.min(lengths[index], index === 0 ? 144 : 72);
        if (!automatic[index] || !short) return { minimum, maximum, major };
        const desired = spans[1 - index] * (lengths[index] / lengths[1 - index]);
        const middle = minimum / 2 + maximum / 2;
        const lower = Math.min(minimum, middle - desired / 2), upper = Math.max(maximum, middle + desired / 2);
        return excelNumber(lower) && excelNumber(upper) && finiteAxis(lower, upper)
            ? { minimum: lower, maximum: upper, major } : { minimum, maximum, major };
    });

    const padded = requested.some((axis, index) => axis.minimum !== axes[index].minimum || axis.maximum !== axes[index].maximum);
    let axisStatus = "";
    if (padded) {
        try {
            for (const [index, request] of requested.entries()) {
                const axis = axes[index];
                if (request.minimum !== axis.minimum) axis.native.minimum = request.minimum;
                if (request.maximum !== axis.maximum) axis.native.maximum = request.maximum;
                if (request.major == null) {
                    // Allow space for a signed scientific label on the horizontal axis.
                    const extreme = Math.max(Math.abs(request.minimum), Math.abs(request.maximum));
                    const spacing = index === 1 ? 18 : extreme >= 1e6 || extreme < 1e-3 ? 100 : 52;
                    const interval = pcaNativeMajor(request.maximum - request.minimum, lengths[index], spacing);
                    if (interval != null) {
                        axis.native.majorUnit = interval;
                        request.major = interval;
                    }
                }
            }
            await context.sync();
        } catch (error) {
            if (!unavailableLayout(error)) throw error;
            axisStatus = "axis-unavailable";
        }
        checkSource();
        axes.forEach(axis => axis.native.load("minimum,maximum,majorUnit"));
        await context.sync();
        checkSource();
        const containsOriginal = axis => finiteAxis(axis.native.minimum, axis.native.maximum) &&
            axis.native.minimum <= axis.minimum && axis.native.maximum >= axis.maximum;
        const restore = axes.filter((axis, index) => automatic[index] && !containsOriginal(axis));
        if (restore.length) {
            axisStatus = "axis-clamped";
            try {
                for (const axis of restore) {
                    axis.native.minimum = axis.minimum;
                    axis.native.maximum = axis.maximum;
                    if (axis.major == null) axis.native.majorUnit = axis.maximum - axis.minimum;
                    axis.native.load("minimum,maximum,majorUnit");
                }
                await context.sync();
            } catch (error) {
                if (!unavailableLayout(error)) throw error;
            }
            checkSource();
        }
        for (const [index, axis] of axes.entries()) {
            const { minimum, maximum, majorUnit } = axis.native;
            // A clamped automatic display range is usable if it still shows the whole original range.
            // Explicit limits and major units remain subject to normal verification.
            if (automatic[index] && containsOriginal(axis)) {
                axis.minimum = minimum;
                axis.maximum = maximum;
            }
            if (axis.major == null && Number.isFinite(majorUnit) && majorUnit > 0) axis.major = majorUnit;
            if (!axisStatus && (axis.minimum !== requested[index].minimum || axis.maximum !== requested[index].maximum ||
                axis.major !== requested[index].major)) axisStatus = "axis-clamped";
        }
    }

    const [xAxis, yAxis] = axes;
    const layout = await fitWorksheetCorrespondencePlotArea(context, chart, {
        xMinimum: xAxis.minimum, xMaximum: xAxis.maximum, yMinimum: yAxis.minimum, yMaximum: yAxis.maximum
    }, checkSource);
    return axisStatus || layout;
}

function pcaNativeMajor(span, length, spacing) {
    const wanted = span / Math.max(1, Math.min(8, Math.floor(length / spacing)));
    const base = 10 ** Math.floor(Math.log10(wanted));
    const step = [1, 2, 5, 10].map(factor => base * factor).find(value => value >= wanted);
    return step > 0 && excelNumber(step) ? step : null;
}

export function loadWorksheetNativeChart(artifact, geometryProperties) {
    const { chart, backingRange, series, axes, plot } = artifact;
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
    if (artifact.backing.endpointLinks) artifact.endpointFormulas = loadWorksheetBackingFormulas(backingRange);
    const orientation = dendrogramOrientation(plot);
    for (const entry of series) {
        entry.labels?.forEach(({ label }) => label.load(orientation ? "formula,position" : "formula"));
        entry.native.load(plot.scatter.columns ? "name,chartType,gapWidth,overlap" : "name,chartType");
        if (jitterPlot(plot)) {
            entry.native.load("markerStyle,markerSize,markerForegroundColor,markerBackgroundColor,smooth,hasDataLabels");
            entry.native.format.line.load("lineStyle");
        }
        if (correspondenceContribution(plot)) entry.native.load("hasDataLabels");
        if (typeof entry.native.getDimensionValues !== "function" ||
            typeof entry.native.getDimensionDataSourceString !== "function")
            throw new TypeError("Chart range readback unavailable.");
        entry.x = entry.native.getDimensionValues(categoryDimension(plot));
        entry.y = entry.native.getDimensionValues(valueDimension(plot));
        entry.xSource = entry.native.getDimensionDataSourceString(categoryDimension(plot));
        entry.ySource = entry.native.getDimensionDataSourceString(valueDimension(plot));
    }
    for (const [index, { native, grid }] of axes.entries()) {
        native.load(plot.scatter.columns && index === 0 ? "categoryType,tickLabelPosition"
            : plot.scatter.columns?.mirror ? "minimum,maximum,majorUnit,positionAt,numberFormat" : "minimum,maximum,majorUnit");
        native.title.load("text");
        if (orientation) native.load(dendrogramHeightAxis(orientation, index) ? "numberFormat" : "tickLabelPosition");
        if (jitterPlot(plot)) native.load(index === jitterAxisIndex(plot.scatter) ? "tickLabelPosition,numberFormat" : "tickLabelPosition");
        if (grid != null) native.majorGridlines.load("visible");
    }
}

const plotIsPortable = artifact => isPortableNative(artifact.plot);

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

export function loadWorksheetBackingFormulas(range) {
    range.load("formulas");
    const formulas = range.getSpecialCellsOrNullObject("Formulas");
    formulas.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
    return formulas;
}

export function worksheetBackingFormulasMatch(range, areas, backing, worksheetName) {
    if (!backing.endpointLinks) return areas?.isNullObject === true;
    if (areas?.isNullObject !== false || !Array.isArray(areas.areas.items) || !Array.isArray(range.formulas)) return false;
    const { bounds } = backing;
    const remaining = new Set(backing.endpointLinks.map(({ row, column }) => `${bounds.startRow + row}:${bounds.startColumn + column}`));
    for (const area of areas.areas.items) {
        for (let r = area.rowIndex + 1; r <= area.rowIndex + area.rowCount; r++)
            for (let c = area.columnIndex + 1; c <= area.columnIndex + area.columnCount; c++)
                if (!remaining.delete(`${r}:${c}`)) return false;
    }
    return remaining.size === 0 && backing.endpointLinks.every(({ row, column, source }) => {
        const actual = range.formulas[row]?.[column];
        const expected = endpointFormula(source);
        return actual === expected || typeof actual === "string" && actual.endsWith("!" + expected.slice(1)) &&
            actual.startsWith("=") && sameSource(actual, source, worksheetName);
    });
}

// Cleanup may use a snapshot only once it proves our intended chart and linked ranges.
export function ownsWorksheetNativeState(artifact, state, worksheetName) {
    if (!state) return false;
    const { plot, axes, series } = artifact;
    // The series fill has no stable independent readback. Preserve an unverified column
    // drawing and its values if mutation is interrupted after chart creation.
    if (plot.scatter.columns || series.some(entry => entry.labels)) return false;
    const [type, visibleOnly, blanks, title, displayTitle, showLegend, , , legends, axesState, seriesState] = state;
    const isTitled = plot.scatter.displayTitle ?? true;
    const near = (a, b) => Number.isFinite(a) && Math.abs(a - b) <= 1e-10 * Math.max(Math.abs(b), Number.MIN_VALUE);
    const colorMatches = (a, b) => a?.toLowerCase() === b.toLowerCase();
    return type === "XYScatter" && visibleOnly === false && blanks === "NotPlotted" &&
        displayTitle === isTitled && (!isTitled || title === plot.caption) &&
        showLegend === (plot.scatter.showLegend ?? series.length > 1) &&
        (!artifact.legendEntries || legends.length === series.length &&
            legends.every((visible, i) => visible === series[i].spec.legend)) &&
        axesState.every(([min, max, unit, visible, name, showTitle, grid], i) => {
            const axis = axes[i];
            return near(min, axis.minimum) && near(max, axis.maximum) && (axis.major == null || near(unit, axis.major)) &&
                name === axis.title && showTitle === (axis.title.length > 0) && visible === !(i === 1 && plot.scatter.hideY === true) &&
                (axis.grid == null || grid === axis.grid);
        }) &&
        seriesState.length === series.length &&
        seriesState.every(([name, type, marker, fg, bg, size, smooth, color, line, weight, x, y], i) => {
            const { spec, xRange, yRange } = series[i];
            return name === spec.name && type === seriesType(spec) && marker === markerStyle(spec, plot, i) &&
                smooth === false && colorMatches(color, spec.color) && line === lineStyle(spec) &&
                (!spec.markers || colorMatches(fg, jitterPlot(plot) ? "#242424" : spec.color) && colorMatches(bg, spec.color) &&
                    (!spec.plus || size === 5) && (!jitterPlot(plot) || size === plot.scatter.jitterMarkerSize)) &&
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
    const columns = plot.scatter.columns;
    const orientation = dendrogramOrientation(plot);
    return chart.chartType === chartType(plot) &&
        (plot.scatter.displayTitle === false || chart.title.text === plot.caption) && chart.series.count === series.length &&
        (!plotIsPortable(artifact) || chart.title.visible === plot.scatter.displayTitle &&
            chart.legend.visible === plot.scatter.showLegend &&
            chart.series.items.every((native, i) => native.name === series[i].spec.name &&
                native.chartType === plottedSeriesType(plot, series[i].spec)) &&
            (!artifact.legendEntries || artifact.legendEntries.every((entry, i) => entry.visible === series[i].spec.legend))) &&
        axes.every(({ native, title, minimum, maximum, major, grid }, index) => native.title.text === title &&
            (columns && index === 0 ? native.categoryType === "TextAxis" && native.tickLabelPosition === "Low"
                : sameNumber(native.minimum, minimum) && sameNumber(native.maximum, maximum) &&
                  (major == null || sameNumber(native.majorUnit, major)) &&
                  (grid == null || native.majorGridlines.visible === grid) &&
                  (!jitterPlot(plot) || native.tickLabelPosition === "Low" && (index !== jitterAxisIndex(plot.scatter) ||
                      native.numberFormat === jitterAxisFormat(plot.scatter))) &&
                  (!columns?.mirror || native.positionAt === 0 && native.numberFormat === valueAxisFormat) &&
                  (!orientation || (dendrogramHeightAxis(orientation, index)
                      ? native.numberFormat === dendrogramHeightFormat(plot.scatter, index) : native.tickLabelPosition === "None")))) &&
        series.every(({ native, spec, x, y, xRange, yRange, xSource, ySource, labels }) => native.name === spec.name &&
            native.chartType === plottedSeriesType(plot, spec) &&
            (!jitterPlot(plot) || native.markerStyle === "Circle" && native.markerSize === plot.scatter.jitterMarkerSize &&
                native.markerForegroundColor?.toUpperCase() === "#242424" && native.markerBackgroundColor?.toUpperCase() === spec.color.toUpperCase() &&
                native.smooth === false && native.hasDataLabels === false && native.format.line.lineStyle === "None") &&
            (columns ? native.gapWidth === columns.gapWidth && native.overlap === columns.overlap &&
                (!correspondenceContribution(plot) || native.hasDataLabels === false) &&
                Array.isArray(x.value) && x.value.length === columns.labels.length &&
                x.value.every((label, index) => label === columns.labels[index])
                : compareData(x.value, spec.x)) && compareData(y.value, spec.y) &&
            sameSource(xSource.value, xRange, worksheetName) && sameSource(ySource.value, yRange, worksheetName) &&
            (!labels || labels.every(({ label, bounds }) => sameSource(label.formula, bounds, worksheetName) &&
                (!orientation || label.position === dendrogramLabelPosition[orientation])))) &&
        (!backing.endpointLinks || worksheetBackingFormulasMatch(backingRange, artifact.endpointFormulas, backing, worksheetName)) &&
        (!backingRange || (Array.isArray(backingRange.values) && backingRange.values.length === backing.values.length &&
        backing.values.every((row, r) => Array.isArray(backingRange.values[r]) && backingRange.values[r].length === row.length &&
            row.every((cell, c) => typeof cell === "number" ? sameNumber(backingRange.values[r][c], cell) : backingRange.values[r][c] === cell))));
}
