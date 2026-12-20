// Production Blazor/Core/Common against the controlled Office workbook adapter.
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const path = fileURLToPath(import.meta.url);
const fixture = readFileSync(new URL('../helpers/pilotWorkbook.mjs', import.meta.url), 'utf8')
    .replace('export function pilotWorkbook', 'function pilotWorkbook') + String.raw`
const book = globalThis.__officeBook = pilotWorkbook();
book.cells.clear();
[[12,3],[5,20]].forEach((row,r) => row.forEach((value,c) => book.state.setCell(r+1,c+1,value)));
book.state.selected = { row: 1, col: 1, rows: 2, cols: 2 };
globalThis.Office = book.scope.Office;
globalThis.Excel = book.scope.Excel;
Office.context.displayLanguage = 'sk-SK';
`;

export const workbookFixture = fixture;

export async function checkOfficePane({ evaluate, send }, folder) {
    const report = { simulatedOffice: true, languages: {}, routeIds: [] };
    const get = id => 'document.getElementById(' + JSON.stringify(id) + ')';
    const wait = async expression => {
        for (let attempt = 0; attempt < 400; attempt++) {
            const result = await evaluate(expression);
            if (result) return result;
            await new Promise(resolve => setTimeout(resolve, 75));
        }
        throw new Error('Timed out waiting for ' + expression + ', last status ' +
            await evaluate('document.querySelector("#pilot-status")?.textContent'));
    };
    const change = (id, value, event = 'change') => evaluate(
        '(() => {const e=' + get(id) + ', value=' + JSON.stringify(value) +
        '; if(e.type==="checkbox") e.checked=value; else e.value=value;e.dispatchEvent(new Event(' +
        JSON.stringify(event) + ',{bubbles:true}));})()');
    const click = async expression => {
        await wait('!!(' + expression + ') && !(' + expression + ').matches(":disabled")');
        await evaluate('(' + expression + ').click()');
    };
    const button = name => '[...document.querySelectorAll("button")].find(b=>b.textContent.trim()===' + JSON.stringify(name) + ')';
    const status = code => wait('document.querySelector("#pilot-status code")?.textContent===' + JSON.stringify(code) +
        ' && document.querySelector(".analysis-pilot")?.getAttribute("aria-busy")==="false"');
    const countGroup = 'Contingency Table Analysis';
    const method = 'contingency.two-by-two';
    await wait('!!document.querySelector("#analysis-group") && !document.querySelector("#retry-initialization").disabled');
    const noPreview = 'document.querySelector("#spec-toggle, #spec-worksheet, [aria-controls=spec-preview]")===null';
    const categories = await evaluate('[...document.querySelector("#analysis-group").options].slice(1).map(o=>o.value)');
    for (const category of categories) {
        await change('analysis-group', category);
        report.routeIds.push(...await evaluate('[...document.querySelector("#analysis-method").options].slice(1).filter(o=>!o.disabled).map(o=>o.value)'));
        assert.equal(await evaluate(noPreview), true);
    }
    assert.equal(new Set(report.routeIds).size, 46);
    assert.ok(report.routeIds.includes(method));
    for (const slovak of [false, true]) {
        if (slovak) {
            await click(get('options-tab'));
            await change('global-force-english', false);
            await click(get('global-save'));
            await click(get('analysis-tab'));
            await wait('document.querySelector("#analysis-navigation-title").textContent==="Vyberte analýzu"');
        }
        await change('analysis-group', countGroup);
        await change('analysis-method', method);
        await change('two-by-two-mode', 'entered');
        assert.equal(await evaluate(noPreview), true);
        const headers = await evaluate('[...document.querySelectorAll(".two-by-two-counts thead th")].map(e=>e.textContent.trim())');
        assert.deepEqual(headers, slovak ? ['Stĺpec 1', 'Stĺpec 2'] : ['Column 1', 'Column 2']);
        for (const [id, value] of Object.entries({a:'12',b:'3',c:'5',d:'20'}))
            await change('two-by-two-' + id, value, 'input');
        for (const width of [280,320,400,600]) {
            await send('Emulation.setDeviceMetricsOverride', { width, height: 900, deviceScaleFactor: 1, mobile: false });
            for (const zoom of [1,1.5]) {
                await evaluate('document.documentElement.style.zoom=' + zoom);
                const geometry = await evaluate(String.raw`(() => {
                    const inputs = [...document.querySelectorAll(".two-by-two-counts input")];
                    return inputs.map(e => { const r = e.getBoundingClientRect();return [e.id,r.x,r.y,r.width,!!e.labels.length]; });
                })()`);
                assert.deepEqual(geometry.map(row => row[0]), ['two-by-two-a','two-by-two-b','two-by-two-c','two-by-two-d']);
                assert.ok(geometry.every(row => row[3]>15 && row[4]));
                const [a,b,c,d] = geometry;
                assert.ok(a[1] < b[1] && Math.abs(a[1]-c[1]) < 1 && Math.abs(b[1]-d[1]) < 1);
                assert.ok(Math.max(a[2],b[2]) < Math.min(c[2],d[2]));
            }
        }
        await evaluate('document.documentElement.style.zoom=1');
        await send('Emulation.setDeviceMetricsOverride', { width: 320, height: 900, deviceScaleFactor: 1, mobile: false });
        assert.equal(await evaluate('document.querySelector("#two-by-two-a").focus(); document.activeElement.id'), 'two-by-two-a');
        for (const id of ['two-by-two-b','two-by-two-c','two-by-two-d']) {
            await send('Input.dispatchKeyEvent', {type:'keyDown', key:'Tab', code:'Tab', windowsVirtualKeyCode:9});
            await send('Input.dispatchKeyEvent', {type:'keyUp', key:'Tab', code:'Tab', windowsVirtualKeyCode:9});
            assert.equal(await evaluate('document.activeElement.id'), id);
        }
        await evaluate('document.querySelector(".two-by-two-counts").scrollIntoView({block:"center"}); new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
        const lang = slovak ? 'sk' : 'en';
        if (folder) {
            mkdirSync(folder, {recursive:true});
            const shot = await send('Page.captureScreenshot');
            writeFileSync(join(folder,'two-by-two-' + lang + '.png'), Buffer.from(shot.data,'base64'));
        }
        const run = button(slovak ? 'Spustiť analýzu' : 'Run analysis');
        const write = button(slovak ? 'Zapísať výsledky' : 'Write results');
        const confirm = button(slovak ? 'Zapísať skontrolované výsledky' : 'Write inspected results');
        const mutations = () => evaluate('__officeBook.state.mutations');
        const zero = await mutations();
        await change('two-by-two-a','1.5','input');
        await click(run); await status('input.validation-failed');
        assert.equal(await mutations(), zero);
        await change('two-by-two-a','12','input');
        await click(run); await status('analysis.completed');
        assert.equal(await mutations(), zero);
        const numberCells = 'Array.from(document.querySelectorAll(".analysis-pilot table td")).map(cell=>cell.textContent.trim()).filter(value=>/^-?\\d/.test(value))';
        const entered = await evaluate(numberCells);
        for (const count of ['12','3','5','20']) assert.ok(entered.includes(count));
        await change('output-start',"'Input'!" + (slovak ? 'J250' : 'J1'),'input');
        await click(write); await status('output.occupancy-empty');
        assert.equal(await mutations(), zero);
        await click(confirm); await status('output.completed');
        const enteredWrites = await mutations();
        assert.ok(enteredWrites > zero);
        await change('two-by-two-mode','worksheet');
        await change('input-reference',"'Input'!A1:B2",'input');
        await click(run); await status('analysis.completed');
        assert.deepEqual(await evaluate(numberCells), entered);
        assert.equal(await mutations(), enteredWrites);
        await change('output-start',"'Input'!" + (slovak ? 'AF250' : 'AF1'),'input');
        await click(write); await status('output.occupancy-empty');
        assert.equal(await mutations(), enteredWrites);
        await click(confirm); await status('output.completed');
        assert.ok(await mutations() > enteredWrites);
        report.languages[lang] = {widths:[280,320,400,600], zoom:[1,1.5], keyboard:true, invalidRefusal:true,
            enteredAndWorksheetNumericReadback:true, verifiedWrites:2, headers};
    }
    return report;
}

if (process.argv[1] && resolve(process.argv[1]) === path) {
    const endpoint = process.env.BESH_OFFICE_CDP ?? 'http://127.0.0.1:9227';
    const url = process.env.BESH_OFFICE_URL ?? 'https://localhost:7141/';
    const target = await (await fetch(endpoint + '/json/new?about:blank',{method:'PUT'})).json();
    const socket = new WebSocket(target.webSocketDebuggerUrl);
    const pending = new Map();
    const exceptions = [];
    let serial = 0;
    await new Promise(resolve=>socket.addEventListener('open',resolve,{once:true}));
    const send = (method,params = {}) => new Promise((ok,no)=>{
        const id=++serial;
        pending.set(id,[ok,no]);
        socket.send(JSON.stringify({id,method,params}));
    });
    const evaluate = async expression => {
        const response = await send('Runtime.evaluate',{expression,awaitPromise:true,returnByValue:true});
        assert.equal(response.exceptionDetails,undefined,expression);
        return response.result.value;
    };
    socket.addEventListener('message', async event => {
        const message = JSON.parse(event.data);
        if (message.id) {
            const [ok,no] = pending.get(message.id);
            pending.delete(message.id);
            message.error ? no(new Error(JSON.stringify(message.error))) : ok(message.result);
        } else if (message.method === 'Runtime.exceptionThrown') {
            exceptions.push(message.params.exceptionDetails.text);
        } else if (message.method === 'Fetch.requestPaused') {
            await send('Fetch.fulfillRequest',{requestId:message.params.requestId,responseCode:200,
                responseHeaders:[{name:'Content-Type',value:'text/javascript'}],body:Buffer.from(workbookFixture).toString('base64')});
        }
    });
    try {
        await send('Runtime.enable');
        await send('Page.enable');
        await send('Fetch.enable',{patterns:[{urlPattern:'https://officeapis.public.onecdn.static.microsoft/1/office.js'}]});
        const start = new URL(url);
        start.searchParams.set('beshOfficeDiagnostics','1');
        await send('Page.navigate',{url:start.toString()});
        const folder = process.env.BESH_OFFICE_EVIDENCE ?? resolve(dirname(path),'../../../TestResults/office-pane');
        const report = await checkOfficePane({evaluate,send}, folder);
        assert.deepEqual(exceptions, []);
        console.log(JSON.stringify(report,null,2));
    } finally {
        await send('Page.close');
        socket.close();
    }
}
