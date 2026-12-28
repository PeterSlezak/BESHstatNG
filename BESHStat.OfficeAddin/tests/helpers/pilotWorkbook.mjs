// In-memory Office boundary only. Production writer/reader algorithms are imported unchanged by tests.
export function pilotWorkbook() {
    const events = new Map(), sheets = new Map(), cells = new Map(), fonts = new Map();
    const fills = new Map(), borders = new Map(), formats = new Map(), images = [], charts = [], notes = new Map();
    const state = { document: { mode: "readWrite" }, selected: { row: 1, col: 1, rows: 4, cols: 3 }, sheetId: "sheet-1", sheetName: "Input",
        runs: 0, syncs: 0, mutations: 0, loads: [], merged: false, tables: false, pivots: false, protected: false, bookProtected: false,
        hook: async () => {}, hookAfter: async () => {}, rejectCommit: false, added: 0, columnWidth: 60, rowHeight: 15,
        columnWidths: new Map(), rowHeights: new Map(), nativeCharts: false, worksheetNotes: false, chartOps: [],
        legendEntries: true, columnCharts: false, workbookName: "Review workbook.xlsx",
        chartPlotArea: true, plotAreaReads: [], plotAreaWrites: [] };
    sheets.set(state.sheetId, { id: state.sheetId, name: state.sheetName });
    const key = (id, r, c) => `${id}:${r}:${c}`;
    function cell(id, r, c) { return cells.get(key(id, r, c)) || { value: "", type: "Empty", formula: "", format: "General" }; }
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
                                if (!labels.has(index)) labels.set(index, { load() {} });
                                return { dataLabel: labels.get(index) };
                            } },
                            format: { line: {}, fill: { setSolidColor(color) { this.color = color; } } }, load() {},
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
                                queue.push(() => { result.value = (["XValues", "Categories"].includes(dimension) ? entry.xRange : entry.yRange).address; });
                                return result;
                            },
                            getDimensionValues(dimension) {
                                const result = {};
                                queue.push(() => {
                                    const range = ["XValues", "Categories"].includes(dimension) ? entry.xRange : entry.yRange;
                                    result.value = Array.from({ length: range.rowCount }, (_, index) =>
                                        String(cell(data.id, range.rowIndex + index + 1, range.columnIndex + 1).value));
                                    if (state.chartReadbackMismatch && ["XValues", "Categories"].includes(dimension)) result.value[0] = "-999";
                                });
                                return result;
                            } };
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
                                queue.push(() => { result.value = (dimension === "XValues" ? item.xRange : item.yRange).address; });
                                return result;
                            } }))
                        } : undefined, delete() {
                            queue.push(() => {
                                charts.splice(charts.indexOf(chart), 1);
                                state.chartOps.push(["chart.delete", state.syncs]);
                            });
                        } })); }); },
                    add: state.nativeCharts ? ((type, seed) => nativeChart(data, type, seed)) : undefined },
                notes: {
                    getItemOrNullObject(address) {
                        const reply = {}, anchor = obj.getRange(address);
                        queue.push(() => { reply.isNullObject = !notes.has(key(data.id, anchor.rowIndex + 1, anchor.columnIndex + 1)); });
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
                    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(text);
                    const col = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
                    if (!m) throw new Error("Invalid test generated bounds");
                    return range(data, Number(m[2]), col(m[1]), Number(m[4]) - Number(m[2]) + 1, col(m[3]) - col(m[1]) + 1);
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
                        for (let c = col; c < col + cols; c++) cells.delete(key(data.id, r, c));
                    state.chartOps.push(["range.clear", state.syncs, obj.address]);
                }); },
                get values() { return loaded.values; }, set values(values) { check(); queue.push(() => {
                    if (state.rejectCommit) throw new Error("simulated write refusal");
                    state.mutations++;
                    values.forEach((line, r) => line.forEach((value, c) => {
                        if (typeof value === "string" && value.startsWith("'")) value = value.slice(1);
                        cells.set(key(data.id, row + r, col + c), { value, formula: value, hasFormula: false,
                            type: value === "" ? "Empty" : typeof value === "number" ? "Double" : typeof value === "boolean" ? "Boolean" : "String", format: "General" });
                    })); state.emit("onChanged", { worksheetId: data.id, address: obj.address });
                }); },
                get numberFormat() { return loaded.numberFormat; }, set numberFormat(formats) { queue.push(() => {
                    formats.forEach((line, r) => line.forEach((format, c) => { cell(data.id, row + r, col + c).format = format; }));
                }); },
                load(properties) { check(); state.loads.push(properties); queue.push(() => {
                    const requested = properties.split(",");
                    if (requested.includes("values")) loaded.values = matrix(x => x.value);
                    if (requested.includes("numberFormat")) loaded.numberFormat = matrix(x => x.format);
                    if (requested.includes("valueTypes")) obj.valueTypes = matrix(x => x.type);
                    if (requested.includes("formulas")) obj.formulas = matrix(x => x.formula);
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
                        const selected = [...cells].map(([k,v])=>({coordinates:k.split(':'),v})).filter(x=>x.coordinates[0]===data.id&&x.v.hasFormula&&
                            Number(x.coordinates[1])>=row&&Number(x.coordinates[1])<row+rows&&Number(x.coordinates[2])>=col&&Number(x.coordinates[2])<col+cols)
                            .map(x=>({rowIndex:Number(x.coordinates[1])-1,columnIndex:Number(x.coordinates[2])-1,rowCount:1,columnCount:1})).sort((a,b)=>a.columnIndex-b.columnIndex||a.rowIndex-b.rowIndex);
                        const areas=[];for(const item of selected){const last=areas.at(-1);if(last&&last.columnIndex===item.columnIndex&&last.rowIndex+last.rowCount===item.rowIndex)last.rowCount++;else areas.push({...item});}
                        o.isNullObject=areas.length===0;o.areaCount=areas.length;o.areas.items=areas;
                    });return o;
                },
                getUsedRangeOrNullObject(valuesOnly) {
                    if (valuesOnly !== true) throw Error("Expected values-only normalization");
                    const used = { load() { queue.push(() => {
                        const matching = [...cells].map(([key, value]) => ({ parts: key.split(':'), value }))
                            .filter(x => x.parts[0] === data.id && Number(x.parts[1]) >= row && Number(x.parts[1]) < row + rows &&
                                Number(x.parts[2]) >= col && Number(x.parts[2]) < col + cols && x.value.type !== 'Empty' &&
                                !(state.ignoreEmptyFormulaValues && x.value.hasFormula && x.value.value === ''));
                        used.isNullObject = matching.length === 0;
                        if (!used.isNullObject) {
                            const r = matching.map(x => Number(x.parts[1])), c = matching.map(x => Number(x.parts[2]));
                            Object.assign(used, {rowIndex: Math.min(...r) - 1, columnIndex: Math.min(...c) - 1,
                                rowCount: Math.max(...r) - Math.min(...r) + 1, columnCount: Math.max(...c) - Math.min(...c) + 1});
                        }
                    }); return used; } };
                    return used;
                },
                getCell(r, c) {
                    const k = key(data.id, row + r, col + c);
                    function properties(store, id, names) {
                        const loaded = {}, proxy = { load() { queue.push(() => { Object.assign(loaded, store.get(id)); }); } };
                        for (const name of names) Object.defineProperty(proxy, name, {enumerable: true, get() { return loaded[name]; }, set(value) { queue.push(() => { const current=store.get(id)||{};current[name]=value;store.set(id,current); }); }});
                        return proxy;
                    }
                    const format = properties(formats, k, ['horizontalAlignment']);
                    format.font = properties(fonts, k, ['bold','color','name','size']);
                    format.fill = properties(fills, k, ['pattern','color']);
                    format.fill.clear = () => queue.push(() => { fills.set(k, {pattern:'None',color:null}); });
                    format.borders = { getItem: edge => {
                        const id=k+':'+edge, aliases={EdgeTop:[row+r-1,col+c,'EdgeBottom'],EdgeBottom:[row+r+1,col+c,'EdgeTop'],EdgeLeft:[row+r,col+c-1,'EdgeRight'],EdgeRight:[row+r,col+c+1,'EdgeLeft']};
                        const shared=borders.get(id)||{};borders.set(id,shared);
                        if(aliases[edge]){const [rr,cc,other]=aliases[edge];borders.set(key(data.id,rr,cc)+':'+other,shared);}
                        return properties(borders,id,['style','weight','color']);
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
