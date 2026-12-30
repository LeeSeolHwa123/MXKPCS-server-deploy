import assert from "node:assert/strict";
import {planReportFolder,migrateReports} from "./normalize-report-files.mjs";
import {reportMaintenance as api} from "../api/xrf-sharepoint.js";

const id="A-01_20261001_01";
const folder={id:"f",name:"PREC_"+id,eTag:"folder-1",folder:{}};
const file={id:"s",name:"source_12345678-1234-1234-1234-123456789abc_A-01.xls",size:180,
  file:{},parentReference:{id:folder.id},webUrl:"https://example.sharepoint.com/open",eTag:"file-1"};
const row={id:"42",eTag:"item-1",fields:{Title:id,field_6:"A-01.xls",Measured_Date:"2026-10-01"}};
const plan=(files=[file],roots=[folder],rows=[row],precision=[])=>planReportFolder(folder,files,roots,rows,precision);
assert.equal(plan().action,"rename");
assert.equal(plan().name,"A-01.xls");
for(const test of [plan([]),plan([file,file]),plan([{...file,name:"report_12345678-1234-1234-1234-123456789abc_cert.pdf"}]),
  plan([{...file,name:"unknown.xls"}]),plan([file],[folder,{name:id}]),plan([file],[folder],[row,row]),plan([file],[folder],[]),
  plan([file],[folder],[row],[{fields:{field_1:id,field_5:"cert.pdf"}}]),plan([{...file,size:0}])]){
  assert.equal(test.action,"skip");
}
const columns=[],writes=[],log=[];
const m={...api,acquireGraphToken:async()=>"mock",precisionDriveId:async()=>"drive",
  readList:async(_,list)=>list==="XRF_Measurements"?[structuredClone(row)]:[],
  graphGetAll:async url=>structuredClone(url.includes("/columns")?columns:url.includes("/root/children")?[folder]:[file]),
  listUrl:(_,list)=>"https://mock.invalid/"+list,findListItem:async()=>structuredClone(row),
  reportFiles:async()=>[{folderKind:"source",metadata:api.precisionFileMetadata(file,"source")}],
  fetchWithRetry:async(url,opts)=>{
    const data=JSON.parse(opts.body);
    assert(log.length>0);
    writes.push(opts.method);
    if(url.endsWith("/columns")){
      assert.match(data.name,/^(Source|Report)_File_(ID|URL)$/);
      columns.push({name:data.name});return Response.json(data);
    }
    const target=url.endsWith("/fields")?row:url.endsWith("/s")?file:folder;
    assert.equal(opts.headers["If-Match"],target.eTag);
    if(target===row)assert.deepEqual(Object.keys(data),["Source_File_ID","Source_File_URL"]);
    else assert.deepEqual(Object.keys(data),["name"]);
    Object.assign(target===row?target.fields:target,data);
    target.eTag+="n";
    return Response.json(target);
  }};
const dry=[];
assert.equal((await migrateReports({api:m,log:entry=>dry.push(entry)})).planned,1);
assert.equal(dry[0].plans[0].file.name,file.name);
await assert.rejects(()=>migrateReports({api:m,apply:true,log:async()=>{throw Error("scope changed")}}),/scope changed/);
assert.deepEqual(writes,[]);
const snapshot=structuredClone({folder,file,row});
assert.equal((await migrateReports({api:m,apply:true,namesOnly:true,log:async entry=>log.push(entry)})).verified,1);
assert.deepEqual(writes,["PATCH","PATCH"]);
assert.deepEqual(row,snapshot.row);
assert.equal(folder.name,id);
assert.equal(file.name,"A-01.xls");
Object.assign(folder,snapshot.folder);
Object.assign(file,snapshot.file);
writes.length=log.length=0;
await assert.rejects(()=>migrateReports({api:m,apply:true,namesOnly:false,log:async()=>{}}),/참조 열/);
assert.deepEqual(writes,[]);
columns.push({name:"Source_File_ID"},{name:"Source_File_URL"});
const applied=await migrateReports({api:m,apply:true,namesOnly:false,log:async entry=>log.push(structuredClone(entry))});
assert.equal(applied.verified,1);
assert.equal(log[0].plans[0].folder.name,"PREC_"+id);
assert.equal(log[0].plans[0].file.id,"s");
assert.equal(row.fields.Measured_Date,"2026-10-01");
assert.equal(folder.name,id);
assert.equal(file.name,"A-01.xls");
assert.equal(row.fields.Source_File_ID,"s");
assert.equal((await migrateReports({api:m})).planned,0);
assert.deepEqual(writes,["PATCH","PATCH","PATCH"]);
console.log("Report migration dry run, conflicts, ID preservation and repeat run: PASS");
