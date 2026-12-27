const maxRow = 1048576, maxColumn = 16384, gutter = 12;
const maxColumnsMeasured = 64, maxRowsPerPlot = 84;

const letters = number => {
    let result = "";
    for (; number; number = Math.floor((number - 1) / 26))
        result = String.fromCharCode(65 + (number - 1) % 26) + result;
    return result;
};
export const worksheetArea = bounds =>
    `${letters(bounds.startColumn)}${bounds.startRow}:${letters(bounds.endColumn)}${bounds.endRow}`;
export const plotGeometryProperties = "left,top,width,height";
const desiredWidth = plot => plot.sizeInPoints ? plot.width : Math.max(384, Math.min(540, plot.width * 0.75));
const minimumWidth = plot => plot.sizeInPoints ? plot.width - 0.1 : Math.max(300, 120 * plot.width / plot.height);
const laneOrigin = (plan, right) => ({
    row: right ? plan.target.startRow : Math.max(...plan.tables.map(table => table.bounds.endRow)) + 1,
    column: right ? Math.max(...plan.tables.map(table => table.bounds.endColumn)) + 1 : plan.target.startColumn
});

export function newWorksheetPlotBoxes(plan, plots) {
    const right = plots[0].placement === 1;
    const origin = laneOrigin(plan, right);
    let row = origin.row;
    return plots.map(plot => {
        const columns = Math.ceil((desiredWidth(plot) + (right ? gutter : 0)) / 42);
        const height = desiredWidth(plot) * plot.height / plot.width;
        const rows = Math.ceil((height + gutter) / 14);
        const bounds = { startRow: row, endRow: row + rows - 1, startColumn: origin.column, endColumn: origin.column + columns - 1 };
        row += rows;
        return bounds.endRow <= maxRow && bounds.endColumn <= maxColumn ? bounds : null;
    });
}

export function fitNewWorksheetPlot(range, plot) {
    const right = plot.placement === 1;
    const horizontalGap = right ? gutter : 0, verticalGap = right ? 0 : gutter;
    const width = Math.min(desiredWidth(plot), range.width - horizontalGap,
        (range.height - verticalGap) * plot.width / plot.height);
    if (width < minimumWidth(plot)) return null;
    return { left: range.left + horizontalGap, top: range.top + verticalGap, width, height: width * plot.height / plot.width };
}

// All measurements are worksheet points. A caller may provide a worksheet viewport from
// a supported host boundary. The task pane window and Range.getVisibleView are not viewports.
export function measurePlotLane(sheet, plan, plots, right, viewport) {
    const { row, column } = laneOrigin(plan, right);
    if (row > maxRow || column > maxColumn) return () => null;
    const columns = Array.from({ length: Math.min(maxColumnsMeasured, maxColumn - column + 1) }, (_, index) =>
        sheet.getRange(worksheetArea({ startRow: row, endRow: row, startColumn: column + index, endColumn: column + index })));
    const rows = Array.from({ length: Math.min(maxRowsPerPlot * plots.length, maxRow - row + 1) }, (_, index) =>
        sheet.getRange(worksheetArea({ startRow: row + index, endRow: row + index, startColumn: column, endColumn: column })));
    for (const range of columns) range.load("left,width");
    for (const range of rows) range.load("top,height");
    return () => {
        if (columns.some(cell => !Number.isFinite(cell.left) || !Number.isFinite(cell.width) || cell.width < 0) ||
            rows.some(cell => !Number.isFinite(cell.top) || !Number.isFinite(cell.height) || cell.height < 0)) return null;
        const firstColumn = columns.findIndex(cell => cell.width > 0);
        if (firstColumn < 0) return null;
        const left = columns[firstColumn].left + (right ? gutter : 0);
        const measuredEdge = columns.at(-1).left + columns.at(-1).width;
        if (right && viewport && left < viewport.left) return null;
        let nextRow = 0;
        const layout = [];
        for (const plot of plots) {
            const availableWidth = Math.min(measuredEdge, right && viewport ? viewport.right : measuredEdge) - left;
            const width = Math.min(desiredWidth(plot), availableWidth);
            if (width < minimumWidth(plot)) return null;
            const height = width * plot.height / plot.width;
            const startRow = rows.findIndex((cell, index) => index >= nextRow && cell.height > 0);
            if (startRow < 0) return null;
            const top = rows[startRow].top + (right && nextRow === 0 ? 0 : gutter);
            const endRow = rows.findIndex((cell, index) => index >= startRow && cell.top + cell.height >= top + height);
            const endColumn = columns.findIndex((cell, index) => index >= firstColumn && cell.left + cell.width >= left + width);
            if (endRow < 0 || endColumn < 0) return null;
            layout.push({
                bounds: { startRow: row + startRow, endRow: row + endRow,
                    startColumn: column + firstColumn, endColumn: column + endColumn },
                points: { left, top, width, height }
            });
            nextRow = endRow + 1;
        }
        return layout;
    };
}
