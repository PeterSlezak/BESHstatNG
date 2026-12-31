// Playwright scenario using production Debug WASM and simulated workbook interop.
export async function kruskalWallisScenario(page, workbookSource, origin, locale, screenshotDirectory) {
    const report = { locale, browser: page.context().browser()?.version(), simulation: "Office.js workbook", checks: [], errors: [], maxima: {}, pairs: {} };
    const check = (condition, name, actual) => {
        if (!condition) throw new Error(name + ": " + JSON.stringify(actual));
        report.checks.push(name);
    };
    const valid = async code => page.waitForFunction(value => document.querySelector("#pilot-status code")?.textContent === value, code, { timeout: 90000 });
    const run = () => page.getByRole("button", { name: locale === "sk" ? "Spustiť analýzu" : "Run analysis", exact: true }).click();
    const write = () => page.getByRole("button", { name: locale === "sk" ? "Zapísať výsledky" : "Write results", exact: true }).click();
    const errors = error => report.errors.push(error.message);
    page.on("pageerror", errors);
    const worksheet = workbookSource.replace("export function pilotWorkbook", "function pilotWorkbook")
        .replace("state.loads.push(properties);", "state.loads.push(properties); if (data.id === 'sheet-1' && row === 1 && col === 1 && properties === 'values,valueTypes,numberFormat') state.sourceReads++;") + `
        const wb = pilotWorkbook();
        wb.state.sourceReads = 0;
        Object.defineProperty(wb.scope.Office.context, 'displayLanguage', { value: ${JSON.stringify(locale === "sk" ? "sk-SK" : "en-US")} });
        globalThis.Office = wb.scope.Office;
        globalThis.Excel = wb.scope.Excel;
        globalThis.__kwWorkbook = wb;
        const groups = [[1,1,2,2,3],[2,3,3,4],[4,5,6,6,7,9],[7,8,8,9,10]];
        wb.state.setCell(1,10,'Group');
        wb.state.setCell(1,11,'Value');
        let longRow=2;
        for (const [index, values] of groups.entries()) {
            wb.state.setCell(1,index+1,'ABCD'[index]);
            for(let row=0; row<values.length; row++) {
                wb.state.setCell(row+2,index+1,values[row]);
                wb.state.setCell(longRow,10,'ABCD'[index]);
                wb.state.setCell(longRow++,11,values[row]);
            }
        }
        for (const [index, values] of [[1,2,2],[2,3,4],[4,4,5]].entries()) {
            wb.state.setCell(1,index+14,'ABC'[index]);
            for (const [row, value] of values.entries()) wb.state.setCell(row+2,index+14,value);
        }
    `;
    await page.addInitScript(() => {
        const observed = globalThis.__kwWorker = { next: 0, events: [], ticks: 0, failNext: false };
        setInterval(() => observed.ticks++, 10);
        const BrowserWorker = globalThis.Worker;
        globalThis.Worker = class extends BrowserWorker {
            constructor(url, options) {
                super(url, options);
                this.testId = ++observed.next;
                this.addEventListener("message", event => {
                    if (this.isKw) observed.events.push({ worker: this.testId, type: event.data?.kind, ticks: observed.ticks });
                });
            }
            postMessage(message, ...rest) {
                if (message.workflow === "kruskal-wallis") this.isKw = true;
                if (this.isKw && observed.failNext) {
                    observed.failNext = false;
                    setTimeout(() => this.dispatchEvent(new Event("error", { cancelable: true })));
                    return;
                }
                super.postMessage(message, ...rest);
            }
            terminate() {
                if (this.isKw) observed.events.push({ worker: this.testId, type: "terminated", ticks: observed.ticks });
                super.terminate();
            }
        };
    });
    const officeJs = "https://officeapis.public.onecdn.static.microsoft/1/office.js";
    await page.route(officeJs, route => route.fulfill({ contentType: "text/javascript", body: worksheet }));
    try {
        await page.setViewportSize({ width: 360, height: 1150 });
        await page.goto(origin + "/?beshOfficeDiagnostics=1");
        await page.evaluate(() => localStorage.clear());
        await page.reload();
        await page.waitForFunction(() => document.querySelector("#host-code")?.textContent === "office.excel-ready");
        if (locale === "sk") {
            await page.locator("#options-tab").click();
            await page.locator("#global-force-english").uncheck();
            await page.locator("#global-save").click();
            await page.waitForFunction(() => document.querySelector("#effective-interface-language")?.textContent === "Slovenčina");
            await page.locator("#analysis-tab").click();
        }
        await page.locator("#analysis-group").selectOption("Nonparametric");
        await page.locator("#analysis-method").selectOption("nonparametric.kruskal-wallis");
        const method = page.locator("#kw-posthoc-method");
        const adjustment = page.locator("#kw-adjustment");
        check(await method.inputValue() === "Dunn" && await adjustment.inputValue() === "Bonferroni", "interactive defaults");
        check(await page.locator("label[for=kw-posthoc-method]").textContent() ===
            (locale === "sk" ? "Metóda následného porovnania" : "Post hoc method"), "method label locale");
        check(await page.locator("label[for=kw-adjustment]").textContent() ===
            (locale === "sk" ? "Korekcia p-hodnôt" : "P-value adjustment"), "adjustment label locale");
        for (const id of ["descriptive", "box", "fligner", "levene", "squared-ranks", "bartlett"]) {
            const checkbox = page.locator("#kw-" + id);
            check(await checkbox.isChecked(), id + " defaults on");
            await checkbox.uncheck();
        }
        await method.selectOption("ConoverIman");
        check(await adjustment.inputValue() === "Holm", "Conover first choice Holm");
        await adjustment.selectOption("Bonferroni");
        await method.selectOption("None");
        check(await adjustment.isDisabled(), "None disables adjustment");
        await method.selectOption("Dscf");
        check(await adjustment.isDisabled() && (await adjustment.textContent()).includes(
            locale === "sk" ? "Jednokroková (vstavaná)" : "Single-step (built in)"), "DSCF single step displayed");
        check(await method.locator("option:checked").textContent() === "Dwass–Steel–Critchlow–Fligner (DSCF)", "full method name");
        check(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), "360 px pane does not overflow");
        const editorPath = screenshotDirectory + "/kw-" + locale + "-editor.png";
        await method.evaluate(element => element.scrollIntoView({ block: "center" }));
        await page.screenshot({path: editorPath, fullPage: true});
        const alphaLabel = await page.locator("label[for=analysis-alpha]").boundingBox();
        const selectBox = await method.boundingBox();
        const hint = await page.locator("#kw-posthoc-hint").boundingBox();
        await page.screenshot({
            path: screenshotDirectory + "/kw-" + locale + "-controls.png",
            clip: { x: alphaLabel.x - 6, y: alphaLabel.y - 6,
                width: selectBox.x + selectBox.width - alphaLabel.x + 12,
                height: hint.y + hint.height - alphaLabel.y + 12 }
        });
        await method.selectOption("ConoverIman");
        check(await adjustment.inputValue() === "Bonferroni", "edition-specific draft survives method switching");
        await adjustment.selectOption("Holm");
        await method.selectOption("Dunn");
        check(await adjustment.inputValue() === "Bonferroni", "Dunn adjustment restored");
        await page.locator("#input-reference").fill("'Input'!A1:D7");

        async function publish(name) {
            await page.locator("#output-destination").selectOption("1");
            await page.locator("#output-name").fill(name);
            await write();
            await valid("output.completed");
            return page.evaluate(() => {
                const { cells, state, fonts } = __kwWorkbook;
                const identifier = "new-" + state.added;
                return [...cells].filter(([key]) => key.startsWith(identifier + ":")).map(([key, cell]) => {
                    const [, row, column] = key.split(":");
                    return { row: +row, column: +column, value: cell.value, type: cell.type, format: cell.format, color: fonts.get(key)?.color };
                });
            });
        }
        const preview = page.locator("[data-prepared-table]");
        const pairs = ["AB", "AC", "AD", "BC", "BD", "CD"];
        const checkOmnibus = cells => {
            for (const [row, label] of [[5, "P-value (uncorrected)"], [7, "P-value (tie-corrected)"]]) {
                check(cells.find(c => c.row === row && c.column === 1)?.value === label, label);
                const value = cells.find(c => c.row === row && c.column === 2);
                check(value?.type === "Double" && value.format !== "General", label + " is numeric and formatted", value);
            }
        };
        async function inspect(name, pHeader, probabilities, tolerance) {
            await run();
            await valid("analysis.completed");
            check(await preview.count() === 2, name + " omnibus and pair previews");
            check((await preview.nth(1).textContent()).includes("Decision"), name + " preview contains decision");
            const cells = await publish(name);
            checkOmnibus(cells);
            const header = cells.find(cell => cell.value === pHeader);
            check(!!header, name + " written probability heading");
            const rows = cells.filter(cell => cell.column === header.column && cell.row > header.row);
            check(rows.length === 6, name + " six written probabilities", rows);
            let maxError = 0;
            for (const [index, cell] of rows.entries()) {
                const left = cells.find(c => c.row === cell.row && c.column === 1).value;
                const right = cells.find(c => c.row === cell.row && c.column === 2).value;
                check(left + right === pairs[index], name + " pair " + pairs[index], {left, right});
                check(typeof cell.value === "number" && cell.type === "Double" && cell.format !== "General",
                    name + " numeric and formatted " + pairs[index], cell);
                if (pHeader === "Adjusted p-value") {
                    const raw = cells.find(c => c.row === cell.row && c.column === header.column - 1);
                    check(raw?.type === "Double" && raw.format === "General",
                        name + " raw probability has the general number format " + pairs[index], raw);
                }
                maxError = Math.max(maxError, Math.abs(cell.value - probabilities[index]));
                const decision = cells.find(c => c.row === cell.row && c.column === header.column + 1).value;
                check(decision === (probabilities[index] <= .05 ? "Significant" : "Not significant"),
                    name + " decision " + pairs[index], decision);
            }
            report.maxima[name] = maxError;
            report.pairs[name] = rows.map(row => cells.filter(cell => cell.row === row.row).map(cell => cell.value));
            check(maxError <= tolerance, name + " qualified reference tolerance", maxError);
            return cells;
        }
        const raw = [.40676480638, .007784619896, .000258150517, .10218582765, .008910802608, .24799039071];
        const bonferroni = raw.map(p => Math.min(1, p * 6));
        await inspect("Dunn Bonferroni", "Adjusted p-value", bonferroni, 1e-10);
        await adjustment.selectOption("Holm");
        check(await preview.count() === 0, "active adjustment retires result");
        const holm = [.49598078142, .038923099477, .001548903103, .30655748294, .038923099477, .49598078142];
        const holmCells = await inspect("Dunn Holm", "Adjusted p-value", holm, 1e-10);
        await preview.nth(1).evaluate(element => element.scrollIntoView({ block: "center" }));
        await page.screenshot({path: screenshotDirectory + "/kw-" + locale + "-result.png", fullPage: true});
        const holmHeader = holmCells.find(cell => cell.value === "Adjusted p-value");
        const holmFirst = holmCells.find(cell => cell.column === holmHeader.column && cell.row === holmHeader.row + 1).value;
        const rawHeader = holmCells.find(cell => cell.value === "Raw p-value");
        const rawBd = holmCells.find(cell => cell.column === rawHeader.column && cell.row === rawHeader.row + 5);
        check(rawBd.type === "Double" && rawBd.color !== "#32FF32" && Math.abs(rawBd.value - raw[4]) < 1e-10, "raw B–D has no decision emphasis", rawBd);
        const [reads, fits] = await page.evaluate(() => [__kwWorkbook.state.sourceReads, __kwWorker.events.filter(e => e.type === 'fit').length]);
        async function limit(id, value) {
            await page.locator("#options-tab").click();
            await page.locator(id).fill(value);
            await page.locator("#global-save").click();
            await page.waitForFunction(() => document.querySelector(".global-options")?.getAttribute("aria-busy") === "false");
            await page.locator("#analysis-tab").click();
        }
        await limit("#global-output-cells", "51");
        const short = await publish("Dunn Holm prefix");
        check(await page.locator("#output-truncated").count() === 1, "disclosed worksheet output prefix");
        check(short.filter(c => c.column === holmHeader.column && c.row > holmHeader.row).length === 1,
            "output cutoff inside comparison table");
        check(short.find(c => c.row === holmHeader.row + 1 && c.column === holmHeader.column)?.value === holmFirst,
            "one visible pair retains full-family Holm p");
        await limit("#global-output-cells", "100000");
        const longer = await publish("Dunn Holm replay");
        check(longer.filter(c => c.column === holmHeader.column && c.row > holmHeader.row).length === 6,
            "full family can be published again");
        const [readsAfterReplay, fitsAfterReplay] = await page.evaluate(() => [__kwWorkbook.state.sourceReads, __kwWorker.events.filter(e => e.type === 'fit').length]);
        check(reads > 0 && readsAfterReplay === reads && fits > 0 && fitsAfterReplay === fits,
            "output changes do not reacquire or recalculate", {reads, readsAfterReplay, fits, fitsAfterReplay});

        await method.selectOption("ConoverIman");
        check(await preview.count() === 0, "method change retires preview");
        await inspect("Conover Holm", "Adjusted p-value",
            [.072175253575, .00006658117644, .000001551047986, .004792026685, .00006658117644, .032805412218], 1e-10);
        await page.locator("#group-arrangement").selectOption("2");
        await page.locator("#category-reference").fill("'Input'!J1:J21");
        await page.locator("#values-reference").fill("'Input'!K1:K21");
        await adjustment.selectOption("Bonferroni");
        await inspect("Conover Bonferroni", "Adjusted p-value",
            [.43305152144939696, .0000798974117293682, .0000015510479858544923,
                .009584053370059359, .00009750555885527855, .09841623665512744], 1e-10);
        await page.locator("#group-arrangement").selectOption("0");
        await page.locator("#input-reference").fill("'Input'!N1:P4");
        await adjustment.selectOption("Holm");
        await run(); await valid("analysis.completed");
        const gateOpen = await publish("Conover gate open");
        const corrected = gateOpen.find(c => c.row === 7 && c.column === 2).value;
        check(Math.abs(corrected - .04747181807884437) < 1e-12 &&
            gateOpen.some(c => c.type === "Double" && Math.abs(c.value - .013977644831981774) < 1e-12), "Example A opens Conover at .05");
        await page.locator("#analysis-alpha").fill(".01");
        check(await preview.count() === 0, "alpha change retires preview");
        await run(); await valid("analysis.completed");
        check((await preview.nth(1).textContent()).includes("Inference unavailable"), "Conover gate displays reason");
        const withheld = await publish("Conover withheld");
        check(withheld.some(c => c.value?.toString().includes("greater than alpha")), "published gate reason with supplements off");
        await page.locator("#analysis-alpha").fill(".05");
        await page.locator("#input-reference").fill("'Input'!A1:D7");
        await method.selectOption("Dscf");
        await inspect("DSCF", "Simultaneous p-value",
            [.28157990043, .029719138712, .041838273141, .063952482542, .064647067412, .17805448233], 1e-8);
        await method.selectOption("None");
        await run(); await valid("analysis.completed");
        const omnibus = await publish("None");
        checkOmnibus(omnibus);
        check(omnibus.every(c => c.row <= 7), "None writes omnibus alone");
        await limit("#global-input-cells", "21");
        await method.selectOption("Dunn");
        await run(); await valid("input.truncation-confirmation-required");
        check(await page.locator("#input-truncated").count() === 1 && await preview.count() === 0 && await writeButtonAbsent(),
            "binding input limit demands consent before inference");
        await page.locator("#accept-reduced-input").click();
        await valid("analysis.completed");
        const reduced = await publish("Dunn reduced input");
        check(reduced.find(c => c.row === 2 && c.column === 2)?.value === 16, "only complete retained input rows are admitted");
        check(reduced.filter(c => c.column === holmHeader.column && c.row > holmHeader.row).length === 6,
            "retained input uses all six pairs");
        await limit("#global-input-cells", "100000");
        await method.selectOption("Dscf");
        const startedAt = await page.evaluate(() => {
            const big = __kwWorkbook.state;
            for (let group = 1; group <= 96; group++) {
                big.setCell(40, group, "Group " + group);
                for (let row = 1; row <= 40; row++) big.setCell(40 + row, group,
                    (row * 7 % 41) + (group % 12) * .4 + row / (group + 2));
            }
            return { last: __kwWorker.next, sheets: big.added };
        });
        await page.locator("#input-reference").fill("'Input'!A40:CR80");
        await run();
        const entered = await (await page.waitForFunction(last =>
            __kwWorker.events.find(e => e.worker > last && e.type === "fit"), startedAt.last, { timeout: 90000 })).jsonValue();
        await page.waitForFunction(({ticks, worker}) => __kwWorker.ticks > ticks &&
            !__kwWorker.events.some(e => e.worker === worker && e.type === "fit-finished"), entered);
        await page.locator("button[aria-describedby=cancel-hint]").click();
        await valid("user.cancelled");
        await page.waitForFunction(worker => __kwWorker.events.some(e => e.worker === worker && e.type === "terminated"), entered.worker);
        const stopped = await page.evaluate(({worker, sheets}) => ({
            events: __kwWorker.events.filter(e => e.worker === worker),
            sameSheets: __kwWorkbook.state.added === sheets, ticks: __kwWorker.ticks
        }), {worker: entered.worker, sheets: startedAt.sheets});
        check(stopped.sameSheets && stopped.ticks > entered.ticks && !stopped.events.some(e => e.type === "fit-finished") &&
            await preview.count() === 0 && await writeButtonAbsent(), "in-flight Cancel terminates worker without publishing", stopped);
        report.cancellation = { entered, stopped };

        await page.locator("#input-reference").fill("'Input'!A1:D7");
        await method.selectOption("Dunn");
        await page.evaluate(() => { __kwWorker.failNext = true; });
        await run(); await valid("analysis.worker.startup");
        check(await preview.count() === 0 && await writeButtonAbsent(), "failed worker leaves no publishable result");
        await run(); await valid("analysis.completed");
        check(await preview.count() === 2, "analysis succeeds after cancellation and worker failure");

        await page.getByRole("button", { name: "Reset form", exact: true }).click();
        check(await method.inputValue() === "Dunn" && await adjustment.inputValue() === "Bonferroni", "reset default restored");
        check(await preview.count() === 0 && await page.locator("#analysis-alpha").inputValue() === "0.05",
            "reset clears the retained result and restores inherited alpha");
        check(report.errors.length === 0, "no unhandled application exceptions", report.errors);
        return report;
    } catch (error) {
        console.error(JSON.stringify(await page.evaluate(() => ({
            code: document.querySelector("#pilot-status code")?.textContent,
            text: document.querySelector("#pilot-status")?.textContent,
            workers: globalThis.__kwWorker
        }))));
        throw error;
    } finally {
        await page.unroute(officeJs);
        page.off("pageerror", errors);
    }

    async function writeButtonAbsent() {
        return await page.getByRole("button", { name: locale === "sk" ? "Zapísať výsledky" : "Write results", exact: true }).count() === 0;
    }
}
