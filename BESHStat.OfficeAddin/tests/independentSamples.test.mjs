import test from "node:test";
import assert from "node:assert/strict";
import {readFileSync} from "node:fs";
import {createProductionWriter} from "../wwwroot/js/productionWriter.mjs";
import {createWorkbookTransport} from "../wwwroot/js/workbookAdapter.mjs";
import {pilotWorkbook} from "./helpers/pilotWorkbook.mjs";
const fixture=JSON.parse(readFileSync(new URL("../../BESHStat.WasmSmoke/tests/fixtures/output-plans/mixed-zero.json",import.meta.url),"utf8"));
async function setup(destination=0) {
    const x=pilotWorkbook(),writer=createProductionWriter(x.scope),transport=createWorkbookTransport(x.scope,{writer});
    const designs=[{startRow:5,startColumn:2,rows:["同",1,"",2,3,4,5],address:"B5:B11"},
        {startRow:20,startColumn:7,rows:["同",2,2,5,9],address:"G20:G24"}];
    const sources=[];
    for (const design of designs) {
        design.rows.forEach((v,i)=>x.state.setCell(design.startRow+i,design.startColumn,v));
        const reference={workbookId:"",workbookName:"",worksheetId:"sheet-1",worksheetName:"Input",addressDialect:1,
            address:design.address,startRow:design.startRow,startColumn:design.startColumn,rowCount:design.rows.length,columnCount:1};
        const resolved=await transport.resolveReference(reference);assert.equal(resolved.code,"workbook.ok");
        const id=`independent-${design.startColumn}`;const begin=await transport.beginRead(id,undefined,resolved.reference,false);assert.equal(begin.code,"workbook.ok");
        const tile=await transport.readNext(id);assert.equal(tile.code,"workbook.ok");assert.equal((await transport.finishRead(id)).code,"workbook.ok");
        sources.push({snapshot:{...begin.metadata,rows:tile.rows},handle:resolved.handle});
    }
    const pin=await transport.pinIndependentSources(sources);assert.equal(pin.code,"workbook.ok");
    const plan=structuredClone(fixture);plan.target.worksheetName=destination?"Independent results":"Input";plan.target.destination=destination;
    for(const table of plan.tables) table.autoFit=false;
    const intent={planIdentity:"independent-plan",targetIdentity:"target",workbookIdentity:pin.sessionIdentity,worksheetIdentity:destination?null:"sheet-1",
        worksheetName:plan.target.worksheetName,destination,startRow:plan.target.startRow,startColumn:plan.target.startColumn,
        regions:plan.tables.map(t=>({artifactId:t.artifactId,bounds:t.bounds,mayMutate:true})),reservations:[],guards:[]};
    return {...x,writer,transport,sources,pin,plan,intent};
}
for(const destination of [0,1]) test(`independent nonadjacent unequal-length source lease writes guarded destination ${destination}`,async()=>{
    const x=await setup(destination);assert.equal((await x.transport.checkSource(x.pin.sourceToken)).code,"workbook.ok");
    assert.equal((await x.transport.prepareOutput(x.plan,x.intent,x.pin.sourceToken)).state,0);
    assert.equal((await x.transport.write(x.plan,x.intent)).code,"output.completed");
    for(const source of x.sources) for(let i=0;i<source.snapshot.rowCount;i++) {
        const cell=x.cells.get(`sheet-1:${source.snapshot.startRow+i}:${source.snapshot.startColumn}`);
        assert.ok(cell);assert.equal(cell.value,source.snapshot.rows[i][0].kind===1?source.snapshot.rows[i][0].numberValue:source.snapshot.rows[i][0].textValue);
    }
    assert.equal(x.state.listenerCount(), 9);
    await x.transport.dispose();
    assert.equal(x.state.listenerCount(), 0);
});
test("independent lease does not relax the existing strict long-format alignment route",async()=>{
    const x=await setup();assert.equal((await x.transport.pinSources(x.sources)).code,"input.long-alignment");assert.equal(x.state.mutations,0);await x.transport.dispose();
});
for(const part of [0,1]) for(const defect of ["contents","formula","selection","workbook","cancel","dispose"]) test(`independent source ${part} ${defect} retires consent without mutation`,async()=>{
    const x=await setup();await x.transport.prepareOutput(x.plan,x.intent,x.pin.sourceToken);const source=x.sources[part].snapshot;
    if(defect==="contents")x.state.setCell(source.startRow+1,source.startColumn,999);
    if(defect==="formula")x.cells.get(`sheet-1:${source.startRow+1}:${source.startColumn}`).formula="=123";
    if(defect==="selection")x.state.selected={row:1,col:1,rows:1,cols:1};
    if(defect==="workbook")x.state.document={mode:"readWrite"};
    if(defect==="cancel")x.transport.invalidate();
    if(defect==="dispose")await x.transport.dispose();
    assert.notEqual((await x.transport.checkSource(x.pin.sourceToken)).code,"workbook.ok");
    assert.notEqual((await x.transport.write(x.plan,x.intent)).state,0);assert.equal(x.state.mutations,0);await x.transport.dispose();
});
