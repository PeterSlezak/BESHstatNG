// In-memory Office boundary only. Production writer/reader algorithms are imported unchanged by tests.
export function pilotWorkbook() {
    const events = new Map(), sheets = new Map(), cells = workbookCells();
    const fonts = workbookStyles(["bold", "color", "name", "size"]);
    const fills = workbookStyles(["pattern", "color"]);
    const formats = workbookStyles(["horizontalAlignment"]);
    const borders = workbookStyles(["style", "weight", "color"], borderPosition, borderKeys);
    const images = [], charts = [], notes = new Map();
    const state = { document: { mode: "readWrite" }, selected: { row: 1, col: 1, rows: 4, cols: 3 }, sheetId: "sheet-1", sheetName: "Input",
        runs: 0, syncs: 0, mutations: 0, loads: [], merged: false, tables: false, pivots: false, protected: false, bookProtected: false,
        hook: async () => {}, hookAfter: async () => {}, rejectCommit: false, added: 0, columnWidth: 60, rowHeight: 15,
        columnWidths: new Map(), rowHeights: new Map(), nativeCharts: false, worksheetNotes: false, chartOps: [],
        legendEntries: true, columnCharts: false, workbookName: "Review workbook.xlsx",
        chartPlotArea: true, plotAreaReads: [], plotAreaWrites: [] };
    sheets.set(state.sheetId, { id: state.sheetId, name: state.sheetName });
    const key = (id, r, c) => `${id}:${r}:${c}`;
    const blank = Object.freeze({ value: "", type: "Empty", formula: "", format: "General" });
    function cell(id, r, c) {
        const value = cells.at(id, r, c) ?? blank;
        if (!value.endpointReference) return value;
        const [row, column] = value.endpointReference;
        const endpoint = cells.at(id, row, column);
        return { ...value, value: endpoint?.value ?? 0, type: endpoint?.type === "Empty" ? "Double" : endpoint?.type ?? "Double" };
    }
    state.storedPositions = id => cells.count(id);
    state.storedStyleBytes = () => fonts.bytes() + fills.bytes() + formats.bytes() + borders.bytes();
    state.setCell = (r, c, value, type = typeof value === "number" ? "Double" : "String", formula = value) =>
        cells.set(key(state.sheetId, r, c), { value, type, formula, format: "General", hasFormula: typeof formula === "string" && formula.startsWith("=") && formula !== value });
    for (let c = 1; c <= 3; c++) { state.setCell(1, c, `Group ${c}`); for (let r = 2; r <= 4; r++) state.setCell(r, c, r + c); }
    state.emit = (name, args = {}) => { for (const handler of events.get(name) || []) handler(args); };
    // Snapshot dispatched callbacks: removal cannot recall an already queued host event.
    state.queuedEvent = name => { const handlers = [...events.get(name) || []]; return () => { for (const handler of handlers) handler({}); }; };
    state.listenerCount = () => [...events.values()].reduce((n, set) => n + set.size, 0);
    state.snapshot = () => ({ worksheetId: state.sheetId, worksheetName: sheets.get(state.sheetId).name, startRow: state.selected.row,
        startColumn: state.selected.col, rowCount: state.selected.rows, columnCount: state.selected.cols,
        rows: Array.from({ length: state.selected.rows }, (_, r) => Array.from({ length: state.selected.cols }, (_, c) => {
            const x = cell(state.sheetId, state.selected.row + r, state.selected.col + c);
            const kind = { Empty: 0, Double: 1, String: 2, Boolean: 3, Error: 4 }[x.type];
            return { kind, numberValue: kind === 1 ? x.value : 0, textValue: [2, 4].includes(kind) ? x.value : "", booleanValue: kind === 3 ? x.value : false, numberFormat: x.format, nativeErrorCode: "" };
        })) });
    let nextToken = 0, nextChart = 0;
    const scope = { crypto: { randomUUID: () => `session-token-${++nextToken}` }, Office: {
        DocumentMode: { ReadWrite: "readWrite", ReadOnly: "readOnly" },
        onReady: async () => ({ host: "Excel", platform: "OfficeOnline" }),
        context: { host: "Excel", platform: "OfficeOnline", get document() { return state.document; }, requirements: {
            isSetSupported: (_name, version) => ["1.1", "1.9", "1.17"].includes(version) || (version === "1.7" && state.legendEntries) || (version === "1.8" && state.columnCharts) || (version === "1.15" && state.nativeCharts) || (version === "1.18" && state.worksheetNotes)
        } }
    }, Excel: { async run(first, second) {
        const callback = second || first; state.runs++;
        let alive = true;
        const queue = [], check = () => { if (!alive) throw new Error("expired proxy"); };
        function event(name) {
            return { add(handler) {
                if (!events.has(name)) events.set(name, new Set()); events.get(name).add(handler);
                return { context, remove() { events.get(name).delete(handler); } };
            } };
        }
        function dimensionRange(series, dimension) {
            return ["XValues", "Categories"].includes(dimension) ? series.xRange : series.yRange;
        }
        function dimensionValues(id, series, dimension) {
            const result = {};
            queue.push(() => {
                const range = dimensionRange(series, dimension);
                result.value = Array.from({ length: range.rowCount }, (_, index) =>
                    String(cell(id, range.rowIndex + index + 1, range.columnIndex + 1).value));
                if (state.chartReadbackMismatch && ["XValues", "Categories"].includes(dimension)) result.value[0] = "-999";
            });
            return result;
        }
        function nativeChart(data, type, seed) {
            const axis = () => ({ visible: true, title: { load() {} }, load() {}, categoryType: "Automatic",
                majorGridlines: { visible: false, load() {} },
                tickLabelPosition: "NextToAxis", numberFormat: "General",
                setPositionAt(value) { this.positionAt = value; },
                setCategoryNames(range) { this.source = range.address; } });
            const series = [{ delete() { series.shift(); state.chartOps.push(["seed.delete", state.syncs]); } }];
            const legends = new Map();
            const chart = { sheetId: data.id, id: `chart-${++nextChart}`, chartType: type,
                axes: { categoryAxis: axis(), valueAxis: axis() }, title: { load() {} }, legend: { load() {}, legendEntries: {
                    getItemAt(index) {
                        if (!legends.has(index)) legends.set(index, { visible: true, load() {} });
                        return legends.get(index);
                    }
                } }, legends, load() {},
                series: { items: series, get count() { return series.length; }, load() {},
                    add(name) {
                        const labels = new Map();
                        const entry = { name, gapWidth: 150, overlap: 0, hasDataLabels: state.initialDataLabels,
                            labels, points: { getItemAt(index) {
                                if (state.chartTextLabels === false) throw new TypeError("Linked text labels unavailable");
                                if (!labels.has(index)) labels.set(index, { load() {} });
                                return { dataLabel: labels.get(index) };
                            } },
                            format: { line: { load() {} }, fill: { setSolidColor(color) { this.color = color; } } }, load() {},
                            setXAxisValues(range) {
                                entry.xRange = range;
                                state.chartOps.push(["setXAxisValues", state.syncs, name, range.address]);
                            },
                            setValues(range) {
                                entry.yRange = range;
                                state.chartOps.push(["setValues", state.syncs, name, range.address]);
                            },
                            getDimensionDataSourceString(dimension) {
                                const result = {};
                                queue.push(() => { result.value = dimensionRange(entry, dimension).address; });
                                return result;
                            },
                            getDimensionValues: dimension => dimensionValues(data.id, entry, dimension) };
                        series.push(entry);
                        return entry;
                    } } };
            if (state.chartPlotArea) {
                const custom = {}, observed = {};
                const members = ["insideLeft", "insideTop", "insideWidth", "insideHeight"];
                const automatic = () => ({ insideLeft: 52, insideTop: 34,
                    insideWidth: chart.width - 80, insideHeight: chart.height - 70 });
                let widthAtLayout, heightAtLayout;
                const snapshot = () => ({
                    ...automatic(),
                    ...(custom.position === "Custom" && {
                        ...custom,
                        insideWidth: custom.insideWidth * (chart.width / widthAtLayout),
                        insideHeight: custom.insideHeight * (chart.height / heightAtLayout)
                    })
                });
                chart.plotArea = {
                    snapshot,
                    load() { queue.push(() => {
                        if (state.plotAreaReadFault) throw Object.assign(new Error(), { code: state.plotAreaReadFault });
                        Object.assign(observed, snapshot());
                        state.plotAreaReads.push({ chart: chart.name, ...observed });
                    }); }
                };
                for (const member of [...members, "position"])
                    Object.defineProperty(chart.plotArea, member, {
                        get() { return observed[member]; },
                        set(value) { queue.push(() => {
                            if (state.plotAreaWriteFault) throw Object.assign(new Error(), { code: state.plotAreaWriteFault });
                            const accepted = state.plotAreaClamp && member === "insideWidth" ? automatic().insideWidth : value;
                            custom[member] = typeof accepted === "number" && state.plotAreaRounded ? Math.round(accepted) : accepted;
                            widthAtLayout = chart.width;
                            heightAtLayout = chart.height;
                            state.plotAreaWrites.push({ chart: chart.name, member, value });
                        }); }
                    });
            }
            queue.push(() => {
                if (state.expectChartSeed && (type === "XYScatter" ?
                    cell(data.id, seed.rowIndex + 1, seed.columnIndex + 1).type !== "Double" :
                    cell(data.id, seed.rowIndex + 2, seed.columnIndex + 2).type !== "Double"))
                    throw new Error("Unbound seed at first display");
                charts.push(chart);
                state.chartOps.push(["chart.add", state.syncs, seed?.address]);
                state.mutations++;
            });
            return chart;
        }
        function sheet(data) {
            if (!data) throw Object.assign(new Error(), { code: "ItemNotFound" });
            const obj = { load() { check(); queue.push(() => { if (!sheets.has(data.id)) throw Object.assign(new Error(), { code: "ItemNotFound" }); obj.id = data.id; obj.name = data.name; obj.visibility=data.visibility||'Visible'; }); return obj; },
                getUsedRangeOrNullObject(valuesOnly) {return range(data,1,1,1048576,16384).getUsedRangeOrNullObject(valuesOnly);},
                shapes: { items: [], load() { queue.push(() => { this.items = images.filter(image => image.sheetId === data.id)
                        .map(image => ({ ...image, delete() { queue.push(() => { images.splice(images.indexOf(image), 1); }); } })); }); },
                    addImage(png) {
                        const stored = { sheetId: data.id, png, id: `image-${images.length + 1}`, type: "Image" };
                        const image = { load() { queue.push(() => { image.id = stored.id; image.type = state.plotReadbackMismatch ? "Line" : stored.type; }); } };
                        queue.push(() => { images.push(stored); state.mutations++; });
                        for (const name of ["name", "altTextTitle", "altTextDescription", "lockAspectRatio", "left", "top", "width", "height"])
                            Object.defineProperty(image, name, { get() { return stored[name]; }, set(value) { queue.push(() => { stored[name] = value; }); } });
                        return image;
                    } },
                charts: { items: [], load() { queue.push(() => { this.items = charts.filter(chart => chart.sheetId === data.id)
                        .map(chart => ({ ...chart, series: chart.series ? {
                            load() {}, items: chart.series.items.map(item => ({ ...item, getDimensionDataSourceString(dimension) {
                                const result = {};
                                queue.push(() => { result.value = dimensionRange(item, dimension).address; });
                                return result;
                            }, getDimensionValues: dimension => dimensionValues(data.id, item, dimension) }))
                        } : undefined, delete() {
                            queue.push(() => {
                                charts.splice(charts.indexOf(chart), 1);
                                state.chartOps.push(["chart.delete", state.syncs]);
                            });
                        } })); }); },
                    add: state.nativeCharts ? ((type, seed) => nativeChart(data, type, seed)) : undefined },
                notes: {
                    getItemOrNullObject(address) {
                        const anchor = obj.getRange(address);
                        const identity = key(data.id, anchor.rowIndex + 1, anchor.columnIndex + 1);
                        const reply = { load() { queue.push(() => { reply.content = notes.get(identity); }); return reply; } };
                        queue.push(() => { reply.isNullObject = !notes.has(identity); });
                        return reply;
                    },
                    add(anchor, content) {
                        const identity = key(data.id, anchor.rowIndex + 1, anchor.columnIndex + 1);
                        queue.push(() => {
                            if (notes.has(identity) || state.rejectNote) throw new Error("Cannot add note");
                            notes.set(identity, content);
                        });
                    }
                },
                protection: { protected: false, load() { queue.push(() => { this.protected = state.protected; }); } },
                getRange(text) {
                    if(text===undefined)return range(data,1,1,1048576,16384);
                    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(text);
                    const col = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
                    if (!m) throw new Error("Invalid test generated bounds");
                    return range(data, Number(m[2]), col(m[1]), Number(m[4] ?? m[2]) - Number(m[2]) + 1,
                        col(m[3] ?? m[1]) - col(m[1]) + 1);
                } };
            return obj;
        }
        function range(data, row, col, rows, cols) {
            const letters = n => { let s = ""; for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
            const loaded = {};
            const matrix = fn => Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => fn(cell(data.id, row + r, col + c))));
            const obj = { worksheet: sheet(data), rowIndex: row - 1, columnIndex: col - 1, rowCount: rows, columnCount: cols,
                address: `'${data.name.replace(/'/g, "''")}'!${letters(col)}${row}:${letters(col + cols - 1)}${row + rows - 1}`,
                clear(mode) { queue.push(() => {
                    if (mode !== "Contents") throw new Error("Unexpected clear mode");
                    for (let r = row; r < row + rows; r++)
                        for (let c = col; c < col + cols; c++) cells.remove(data.id, r, c);
                    state.chartOps.push(["range.clear", state.syncs, obj.address]);
                }); },
                get values() { return loaded.values; }, set values(values) { check(); queue.push(() => {
                    if (state.rejectCommit) throw new Error("simulated write refusal");
                    state.mutations++;
                    values.forEach((line, r) => line.forEach((value, c) => {
                        if (typeof value === "string" && value.startsWith("'")) value = value.slice(1);
                        cells.put(data.id, row + r, col + c, { value, formula: value, hasFormula: false,
                            type: value === "" ? "Empty" : typeof value === "number" ? "Double" : typeof value === "boolean" ? "Boolean" : "String", format: "General" });
                    })); state.emit("onChanged", { worksheetId: data.id, address: obj.address });
                }); },
                get formulas() { return loaded.formulas; }, set formulas(formulas) { check(); queue.push(() => {
                    state.mutations++;
                    formulas.forEach((line, r) => line.forEach((formula, c) => {
                        const ref = /^=\$([A-Z]+)\$(\d+)$/.exec(formula);
                        if (!ref) throw new Error("Expected an absolute same-sheet reference.");
                        const column = [...ref[1]].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
                        cells.put(data.id, row + r, col + c, { formula, hasFormula: true, format: "General", type: "Double",
                            endpointReference: [Number(ref[2]), column] });
                    }));
                    state.emit("onChanged", { worksheetId: data.id, address: obj.address });
                }); },
                get numberFormat() { return loaded.numberFormat; }, set numberFormat(formats) { queue.push(() => {
                    formats.forEach((line, r) => line.forEach((format, c) => {
                        const existing = cells.at(data.id, row + r, col + c);
                        if (existing) existing.format = format;
                    }));
                }); },
                load(properties) { check(); state.loads.push(properties); queue.push(() => {
                    const requested = properties.split(",");
                    if (requested.includes("values")) loaded.values = matrix(x => x.value);
                    if (requested.includes("numberFormat")) loaded.numberFormat = matrix(x => x.format);
                    if (requested.includes("valueTypes")) obj.valueTypes = matrix(x => x.type);
                    if (requested.includes("formulas")) loaded.formulas = matrix(x => x.formula);
                    if (requested.includes("hasSpill")) obj.hasSpill = state.spill || false;
                    const measure = (start, count, fallback, overrides) => {
                        let points = count * fallback;
                        for (const [index, value] of overrides)
                            if (index >= start && index < start + count) points += value - fallback;
                        return points;
                    };
                    if (requested.includes("left")) obj.left = measure(1, col - 1, state.columnWidth, state.columnWidths);
                    if (requested.includes("top")) obj.top = measure(1, row - 1, state.rowHeight, state.rowHeights);
                    if (requested.includes("width")) obj.width = measure(col, cols, state.columnWidth, state.columnWidths);
                    if (requested.includes("height")) obj.height = measure(row, rows, state.rowHeight, state.rowHeights);
                }); return obj; },
                getMergedAreasOrNullObject() { const o = {}; queue.push(() => { o.isNullObject = !state.merged; }); return o; },
                getTables() { return { items: state.tables ? [{ id: "table" }] : [], load() {} }; },
                getPivotTables() { return { items: state.pivots ? [{ id: "pivot" }] : [], load() {} }; },
                getSpecialCellsOrNullObject() {
                    const o = {load(){return o;},areas:{items:[],load(){return this;}}};
                    queue.push(() => {
                        const selected = [];
                        cells.visit(data.id, row, col, rows, cols, (r, c, value) => {
                            if (value.hasFormula) selected.push({rowIndex:r-1,columnIndex:c-1,rowCount:1,columnCount:1});
                        });
                        selected.sort((a,b)=>a.columnIndex-b.columnIndex||a.rowIndex-b.rowIndex);
                        const areas=[];for(const item of selected){const last=areas.at(-1);if(last&&last.columnIndex===item.columnIndex&&last.rowIndex+last.rowCount===item.rowIndex)last.rowCount++;else areas.push({...item});}
                        o.isNullObject=areas.length===0;o.areaCount=areas.length;o.areas.items=areas;
                    });return o;
                },
                getUsedRangeOrNullObject(valuesOnly) {
                    if (valuesOnly !== true) throw Error("Expected values-only normalization");
                    const used = { load() { queue.push(() => {
                        let firstRow = Infinity, firstCol = Infinity, lastRow = 0, lastCol = 0;
                        cells.visit(data.id, row, col, rows, cols, (r, c, value) => {
                            if (value.type === 'Empty' || state.ignoreEmptyFormulaValues && value.hasFormula && value.value === '') return;
                            firstRow = Math.min(firstRow, r); firstCol = Math.min(firstCol, c);
                            lastRow = Math.max(lastRow, r); lastCol = Math.max(lastCol, c);
                        });
                        used.isNullObject = lastRow === 0;
                        if (!used.isNullObject) {
                            Object.assign(used, {rowIndex:firstRow-1,columnIndex:firstCol-1,
                                rowCount:lastRow-firstRow+1,columnCount:lastCol-firstCol+1});
                        }
                    }); return used; } };
                    return used;
                },
                getCell(r, c) {
                    const rr = row + r, cc = col + c;
                    function properties(store, position) {
                        let loaded;
                        return new Proxy({ load() { queue.push(() => { loaded = position.read(); }); } }, {
                            get(target, name) { return store.names.has(name) ? loaded?.[name] : Reflect.get(target, name); },
                            set(target, name, value) {
                                if (!store.names.has(name)) return Reflect.set(target, name, value);
                                queue.push(() => position.write(name, value));
                                return true;
                            }
                        });
                    }
                    const format = properties(formats, formats.at(data.id, rr, cc));
                    const fill = fills.at(data.id, rr, cc);
                    format.font = properties(fonts, fonts.at(data.id, rr, cc));
                    format.fill = properties(fills, fill);
                    format.fill.clear = () => queue.push(() => fill.clearFill());
                    format.borders = { getItem: edge => {
                        const [borderRow, borderColumn] = borderPosition(rr, cc, edge);
                        return properties(borders, borders.at(data.id, borderRow, borderColumn));
                    } };
                    const result = { format, load() { queue.push(() => { result.hasFormula = cell(data.id, row + r, col + c).hasFormula || false; }); } };
                    return result;
                } };
            return obj;
        }
        const collection = { items: [], load() { queue.push(() => { collection.items = [...sheets.values()].map(d => ({ ...d,visibility:d.visibility||'Visible' })); }); },
            getCount(){const result={};queue.push(()=>{result.value=sheets.size;});return result;},
            getActiveWorksheet(){return sheet(sheets.get(state.sheetId));},
            getItem(id) { return sheet(sheets.get(id) || [...sheets.values()].find(s => s.name === id)); }, add(name) {
                const data = { id: `new-${++state.added}`, name };
                queue.push(() => { if ([...sheets.values()].some(s => s.name.toUpperCase() === name.toUpperCase())) throw new Error("name collision"); sheets.set(data.id, data); state.mutations++; state.emit("onAdded", { worksheetId: data.id }); });
                // Pending worksheet is usable before creation sync, as in Office.js.
                return sheet(data);
            } };
        for (const name of ["onChanged", "onSelectionChanged", "onNameChanged", "onDeleted", "onAdded", "onActivated", "onProtectionChanged", "onFormatChanged"]) collection[name] = event(name);
        const context = { workbook: { worksheets: collection, load(properties) {
            if (properties === "name") queue.push(() => {
                if (state.workbookNameFault) throw Object.assign(new Error(), { code: state.workbookNameFault });
                this.name = state.workbookName;
            });
        }, getSelectedRange() {
            if (state.multiple) throw Object.assign(new Error(), { code: "InvalidSelection" });
            return range(sheets.get(state.sheetId), state.selected.row, state.selected.col, state.selected.rows, state.selected.cols);
        }, protection: { protected: false, load() { queue.push(() => { this.protected = state.bookProtected; }); } }, onActivated: event("workbook-activated") },
            async sync() { check(); state.syncs++; await state.hook(state.syncs); for (const fn of queue.splice(0)) fn(); await state.hookAfter(state.syncs); } };
        try { return await callback(context); } finally { alive = false; }
    } } };
    return { scope, state, sheets, cells, fonts, fills, borders, formats, images, charts, notes };
}

// Paired borders share the same position, including edits through the adjacent cell.
function borderPosition(row, column, edge) {
    switch (edge) {
        case "EdgeTop": return [row, column * 4];
        case "EdgeBottom": return [row + 1, column * 4];
        case "EdgeLeft": return [row, column * 4 + 1];
        case "EdgeRight": return [row, (column + 1) * 4 + 1];
        case "DiagonalDown": return [row, column * 4 + 2];
        case "DiagonalUp": return [row, column * 4 + 3];
        default: throw new Error("Unsupported simulated border");
    }
}

function borderKeys(sheet, row, position) {
    const column = Math.floor(position / 4);
    switch (position % 4) {
        case 0: return [`${sheet}:${row}:${column}:EdgeTop`, `${sheet}:${row - 1}:${column}:EdgeBottom`];
        case 1: return [`${sheet}:${row}:${column}:EdgeLeft`, `${sheet}:${row}:${column - 1}:EdgeRight`];
        case 2: return [`${sheet}:${row}:${column}:DiagonalDown`];
        default: return [`${sheet}:${row}:${column}:DiagonalUp`];
    }
}

// Sparse tiles hold small style IDs, with one immutable record per distinct style.
// Apply each frequently repeated property transition once, even across many sheets.
function workbookStyles(fields, normalize = (row, column) => [row, column], keysAt) {
    const names = new Set(fields), sheets = new Map(), palette = [undefined];
    const interned = new Map(), transitions = [new Map()];
    const width = 8, height = 32, across = 8193;
    let bytes = 0;
    function intern(style) {
        const key = JSON.stringify(fields.map(name => [Object.hasOwn(style, name), typeof style[name], style[name]]));
        if (interned.has(key)) return interned.get(key);
        const id = palette.length;
        interned.set(key, id);
        palette.push(Object.freeze(style));
        transitions.push(new Map());
        return id;
    }
    function next(id, name, value) {
        const paths = transitions[id];
        let byValue = paths.get(name);
        if (!byValue) paths.set(name, byValue = new Map());
        if (byValue.has(value)) return byValue.get(value);
        const newId = intern({ ...palette[id], [name]: value });
        byValue.set(value, newId);
        return newId;
    }
    function tileAddress(row, column) {
        return Math.floor(row / height) * across + Math.floor(column / width);
    }
    function at(worksheet, row, column) {
        const address = tileAddress(row, column), offset = row % height * width + column % width;
        // The tile reference survives updates, including promotion to a wider palette ID.
        let tile = sheets.get(worksheet)?.get(address);
        function write(id) {
            if (!tile) {
                let tiles = sheets.get(worksheet);
                if (!tiles) sheets.set(worksheet, tiles = new Map());
                tile = tiles.get(address);
                if (!tile) {
                    tile = { data: new Uint16Array(width * height) };
                    bytes += tile.data.byteLength;
                    tiles.set(address, tile);
                }
            }
            if (id > 65535 && tile.data instanceof Uint16Array) {
                bytes += tile.data.byteLength;
                tile.data = Uint32Array.from(tile.data);
            }
            tile.data[offset] = id;
        }
        function readId() {
            tile ??= sheets.get(worksheet)?.get(address);
            return tile?.data[offset] ?? 0;
        }
        return {
            read: () => palette[readId()],
            write: (name, value) => write(next(readId(), name, value)),
            clearFill: () => write(next(next(0, "pattern", "None"), "color", null))
        };
    }
    return {
        names, at, bytes: () => bytes,
        get(key) {
            const [sheet, row, column, edge] = key.split(":");
            const position = at(sheet, ...normalize(Number(row), Number(column), edge));
            if (position.read() === undefined) return undefined;
            // Exposed test edits are copy-on-write. They cannot change another cell's
            // palette entry, but they can change the other side of a shared border.
            return new Proxy({}, {
                get(_target, name) { return position.read()[name]; },
                set(_target, name, value) { position.write(name, value); return true; },
                ownKeys() { return Object.keys(position.read()); },
                getOwnPropertyDescriptor(_target, name) {
                    return Object.hasOwn(position.read(), name) ? { configurable: true, enumerable: true } : undefined;
                }
            });
        },
        *keys() {
            for (const [sheet, tiles] of sheets) for (const [address, { data }] of tiles) {
                const row = Math.floor(address / across) * height, column = (address % across) * width;
                for (let offset = 0; offset < data.length; offset++) if (data[offset] !== 0) {
                    const r = row + Math.floor(offset / width), c = column + offset % width;
                    if (keysAt) yield* keysAt(sheet, r, c);
                    else yield `${sheet}:${r}:${c}`;
                }
            }
        },
        *entries() { for (const key of this.keys()) yield [key, this.get(key)]; },
        *values() { for (const key of this.keys()) yield this.get(key); },
        [Symbol.iterator]() { return this.entries(); }
    };
}

// Store occupied physical positions by worksheet and row. Office loads bounded rectangles;
// the simulator must not enumerate unrelated cells for every tile in a report.
function workbookCells() {
    const sheets = new Map();
    let size = 0;
    return {
        get size() { return size; },
        count(id) { return sheets.get(id)?.count ?? 0; },
        at(id, row, column) { return sheets.get(id)?.rows.get(row)?.get(column); },
        put(id, row, column, value) {
            let sheet = sheets.get(id);
            if (!sheet) sheets.set(id, sheet = { rows: new Map(), count: 0 });
            let line = sheet.rows.get(row);
            if (!line) sheet.rows.set(row, line = new Map());
            if (!line.has(column)) { sheet.count++; size++; }
            line.set(column, value);
        },
        remove(id, row, column) {
            const sheet = sheets.get(id), line = sheet?.rows.get(row);
            if (!line?.delete(column)) return false;
            sheet.count--; size--;
            if (!line.size) sheet.rows.delete(row);
            if (!sheet.count) sheets.delete(id);
            return true;
        },
        clear() { sheets.clear(); size = 0; },
        get(key) { const [id, row, column] = key.split(':'); return this.at(id, +row, +column); },
        has(key) { return this.get(key) !== undefined; },
        set(key, value) { const [id, row, column] = key.split(':'); this.put(id, +row, +column, value); return this; },
        delete(key) { const [id, row, column] = key.split(':'); return this.remove(id, +row, +column); },
        *entries() {
            for (const [id, {rows}] of sheets)
                for (const [row, line] of rows)
                    for (const [column, value] of line) yield [`${id}:${row}:${column}`, value];
        },
        *keys() { for (const [key] of this.entries()) yield key; },
        *values() { for (const [,value] of this.entries()) yield value; },
        [Symbol.iterator]() { return this.entries(); },
        visit(id, row, column, rows, columns, action) {
            const data = sheets.get(id)?.rows;
            if (!data) return;
            const endRow = row + rows, endColumn = column + columns;
            function visitRow(r, line) {
                if (!line) return;
                if (columns <= line.size) {
                    for (let c = column; c < endColumn; c++) {
                        const value = line.get(c);
                        if (value !== undefined) action(r, c, value);
                    }
                } else {
                    for (const [c, value] of line)
                        if (c >= column && c < endColumn) action(r, c, value);
                }
            }
            if (rows <= data.size) {
                for (let r = row; r < endRow; r++) visitRow(r, data.get(r));
            } else {
                for (const [r, line] of data)
                    if (r >= row && r < endRow) visitRow(r, line);
            }
        }
    };
}
