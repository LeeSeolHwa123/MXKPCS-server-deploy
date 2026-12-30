import assert from "node:assert/strict";
import handler,{reportMaintenance as m} from "../api/xrf-sharepoint.js";
import {metals} from "../lib/xrf-input.js";
import {beginImport,prepareImport,linkMissingSource} from "../lib/xrf-import.js";
import XLSX from "xlsx";

const date="2026-04-15",id="C-01_20260415_01",itemId="ITEM_C01";
const elements=Object.fromEntries(metals.map((k,i)=>[k,{rawPpm:String(10+i),rawSigma:"1",rawJudgement:"OK"}]));
const items=["C-01","C-02"].map((field_1,i)=>({id:String(i+1),fields:{Title:i?"other":itemId,field_1,field_9:"ExistingActive"}}));
const initial="PendingImport_12345678-1234-1234-1234-123456789abc";
function report(type="xlsx",code="C01"){
  const grid=[["Element",...metals],["Content(ppm)",10,11,12,13,14,15],["Std.Deviation(ppm)",1,1,1,1,1,1],
    ["Judgment",...metals.map(()=>"OK")],[...Array(14).fill(""),date],["Part Number",code]];
  if(type==="json")return Buffer.from(JSON.stringify({Measured_Date:date,partNumber:code,elements}));
  const book=XLSX.utils.book_new();XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(grid),"Report");
  return XLSX.write(book,{type:"buffer",bookType:type});
}
function mock(type="xlsx",stem="C01_2026-04-15",code="C01"){
  const bytes=report(type,code);
  const p={partNumber:"C-01",itemId,sourceFileName:stem+"."+type,sourceSheet:type==="json"?"":type==="csv"?"Sheet1":"Report",
    role:"Periodic",periodNo:2,elements:structuredClone(elements),measuredDate:date,importFile:{stageId:"stage",driveItemId:"file",size:bytes.length}};
  const folder={id:"stage",name:initial,folder:{childCount:1},parentReference:{id:"root"},eTag:"f1"};
  const file={id:"file",file:{},name:p.sourceFileName,parentReference:{id:"stage"},size:bytes.length,webUrl:"https://example.sharepoint.com/test",eTag:"v1"};
  const row={id:"m",eTag:"r1",fields:{Title:id,field_1:itemId,Measured_Date:date}};
  const results=metals.map(k=>({id:k,eTag:"1",fields:m.rawElementFields(id,k,elements[k])}));
  const log=[];
  const api={...m,precisionDriveId:async()=>"drive",graphRoot:"https://mock.invalid",
    readList:async(_,l)=>structuredClone(l==="XRF_Items"?items:l==="XRF_Measurements"?[row]:results),
    graphGetAll:async()=>[{name:"field_6"}],findListItem:async()=>structuredClone(row),
    namedDriveFolder:async()=>null,
    reportFiles:async(_,name)=>folder.name===name?[{folderKind:"source",metadata:m.precisionFileMetadata(file,"source")}]:[],
    fetchWithRetry:async(url,{method="GET",body,headers})=>{
      if(method!=="GET")log.push(method);
      if(url.endsWith("/root"))return Response.json({id:"root"});
      if(url.endsWith("/stage")){
        if(method==="PATCH"){assert.equal(headers["If-Match"],folder.eTag);folder.name=JSON.parse(body).name;folder.eTag+="n";}
        return Response.json(folder);
      }
      if(url.endsWith("/file"))return Response.json(file);
      if(url.endsWith("/file/content"))return new Response(bytes);
      if(url.endsWith("/IdentityConfirmed.txt:/content")){folder.folder.childCount++;return Response.json({size:10});}
      if(url.endsWith("/m/fields")){
        assert.equal(headers["If-Match"],row.eTag);assert.deepEqual(Object.keys(JSON.parse(body)),["field_6"]);
        Object.assign(row.fields,JSON.parse(body));return Response.json(row.fields);
      }
      throw Error("Unexpected path");
    }};
  return {p,api,folder,file,log,row,results,prepare:()=>prepareImport(api,"site","token",p,items)};
}

{
  const db=mock();
  const api={...db.api,namedDriveFolder:async(_,name,token,create)=>{
    assert.match(name,/^PendingImport_[a-f0-9-]{36}$/);assert.equal(create,true);return {id:"stage"};
  },fetchWithRetry:async(url,opts)=>{
    assert(url.endsWith(":/createUploadSession"));
    assert.equal(JSON.parse(opts.body).item["@microsoft.graph.conflictBehavior"],"fail");
    return Response.json({uploadUrl:"https://example.sharepoint.com/_api/v2.0/uploadSession?test=1"});
  }};
  const start=fileName=>beginImport(api,"site","token",{fileName,size:db.p.importFile.size});
  assert.equal((await start("C01.xlsx")).stageId,"stage");
  for(const name of [undefined,"","../C01.xlsx","report.pdf","bad.exe","X".repeat(160)+".xls"]) {
    await assert.rejects(()=>start(name),{status:400});
  }
}
for(const type of ["xls","xlsx","xlsm","csv","json"]){
  const db=mock(type);
  const source=await db.prepare();assert.deepEqual(db.log,[]);
  assert.equal((await source.publish(id)).id,"file");
  await source.restore();assert.equal(db.folder.name,initial);
  for(const stem of ["C02_2026-12-29_결과","C01_C02-2026-12-29","C-02"]){
    const bad=mock(type,stem);bad.p.importFile.manualIdentityConfirmed=true;
    await assert.rejects(bad.prepare,/품번/);assert.deepEqual(bad.log,[]);
  }
}
for(const mutate of [
  d=>d.p.measuredDate="2099-10-01",d=>d.p.measuredDate="2026-04-16",d=>d.file.parentReference.id="wrong",
  d=>d.folder.folder.childCount=2,d=>d.p.importFile=null,d=>d.p.elements.Pb.rawPpm="999",d=>delete d.p.elements.Hg,
  d=>d.p.elements.Cr.rawSigma="",d=>d.p.elements.Br.rawJudgement="NG",d=>d.file.size++,d=>d.folder.name="RevisionLock"
]){
  const d=mock();mutate(d);await assert.rejects(d.prepare);assert.deepEqual(d.log,[]);
}
{
  const d=mock("xlsx","sample","");
  await assert.rejects(d.prepare,/직접 확인/);
  d.p.importFile.manualIdentityConfirmed=true;
  const source=await d.prepare();await source.publish(id);assert.deepEqual(d.log,["PUT","PATCH"]);
}
for(const mismatch of [true,false]){
  const d=mock();if(mismatch)d.results[3].fields.field_3="123";
  const before=structuredClone(d.results);
  const action=()=>linkMissingSource(d.api,"site","token",{...d.p,measurementId:id});
  if(mismatch){await assert.rejects(action,/원소값/);assert.deepEqual(d.log,[]);}
  else {await action();assert.equal(d.row.fields.field_6,d.p.sourceFileName);}
  assert.deepEqual(d.results,before);
}

// Exercise the actual HTTP handler and all seven creation failure points. No external network.
const oldFetch=globalThis.fetch,original={...m},secret=process.env.MXKPCS_CLIENT_SECRET,logError=console.error;
try{
  process.env.MXKPCS_CLIENT_SECRET="test-only";console.error=()=>{};
  for(const registration of [false,true])for(const failAt of [-1,0,1,2,3,4,5,6,7,...(registration?[8,9]:[])]){
    const db=mock();Object.assign(m,db.api);
    if(failAt===-1)db.p.elements.Pb.rawSigma="wrong";
    const writes=new Map();let count=0;
    globalThis.fetch=async(url,opts={})=>{
      const path=new URL(url).pathname;
      if(path.includes("/oauth2/"))return Response.json({access_token:"mock"});
      if(path.endsWith("/columns"))return Response.json({value:[{name:"field_7"}]});
      if(opts.method==="POST"){
        count++;
        if(count===failAt)return Response.json({error:"interrupted"},{status:409});
        const row={id:String(count),fields:JSON.parse(opts.body).fields};writes.set(row.id,row);
        return Response.json(row);
      }
      if(opts.method==="DELETE"){writes.delete(path.split("/").at(-1));return new Response(null,{status:204});}
      return Response.json({value:path.includes("/lists/XRF_Items/")&&!registration?items:[]});
    };
    const response={setHeader(){},end(v){this.body=JSON.parse(v);}};
    const body=registration?{action:"createRequest",payload:{partNumber:db.p.partNumber,itemId,requestType:"New",
      xrfInputMode:"upload",requestedDate:date,form:{},item:{},initialMeasurement:db.p}}:{action:"saveMeasurement",payload:db.p};
    await handler({method:"POST",headers:{},body},response);
    if(failAt===0){
      assert.equal(response.statusCode,200,response.body.error);
      const header=writes.get(registration?"3":"1").fields;
      assert.equal(writes.size,registration?9:7);assert.equal(header.Title,id);
      assert.equal(header.field_7,"Report [[MXKPCS:Period_No="+(registration?0:2)+"]]");
      assert.equal(db.folder.name,id);
    }else{
      assert.equal(response.body.ok,false);assert.equal(writes.size,0);
      assert.equal(count,Math.max(failAt,0));assert.equal(db.folder.name,initial);
    }
  }
}finally{
  globalThis.fetch=oldFetch;Object.assign(m,original);console.error=logError;
  if(secret===undefined)delete process.env.MXKPCS_CLIENT_SECRET;else process.env.MXKPCS_CLIENT_SECRET=secret;
}
console.log("Import validation, original recovery, seven write failures and rollback: PASS");
