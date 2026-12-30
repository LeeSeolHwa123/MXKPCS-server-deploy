import assert from "node:assert/strict";
import * as XLSX from "xlsx";
import {reportMaintenance as base} from "../api/xrf-sharepoint.js";
import {handleRevision,revisionSheet} from "../lib/xrf-revision.js";
import {metals,validateRevisionFile} from "../lib/xrf-input.js";

const id="A-01_20251115_01",partNumber="A-01",day="2025-11-15",itemId="ITEM_A01";
const before=metals.map((_,i)=>[String(i+10),"1","OK"]);
const after=metals.map((_,i)=>[String(i+21),"2","OK"]);
function workbook(duplicate=false,bookType="xlsx",measuredDate=day) {
  const g=[["Element",...metals,...(duplicate?["Pb"]:[])],["Content(ppm)",...after.map(a=>a[0])],
    ["Std.Deviation(ppm)",...after.map(a=>a[1])],["Judgment",...after.map(a=>a[2])],[...Array(14).fill(""),measuredDate],[],["Sample Name","",partNumber]];
  const book=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(g),"Sample");
  return XLSX.write(book,{type:"buffer",bookType});
}
const bytes=workbook();
const p={measurementId:id,partNumber,itemId,measuredDate:day,previousVersion:"v1",periodNo:1,fileName:"A-01.xlsx",size:bytes.length,
  previousId:"old",previousName:"old.xls",before,after,sourceSheet:"Sample",reason:"Correction",adminPassword:"fake"};
assert.deepEqual(validateRevisionFile(bytes,p.fileName,p),after);
// Excel stores a date-formatted O5 as a serial number in the raw report.
for(const type of ["xls","xlsx","xlsm"]){
  const serial=workbook(false,type,46314);
  const expected={...p,measuredDate:"2026-10-19"};
  assert.deepEqual(validateRevisionFile(serial,"A-01."+type,expected),after);
  assert.throws(()=>validateRevisionFile(serial,"A-01."+type,{...expected,measuredDate:"2026-10-20"}),/측정일/);
}
for(const type of ["xls","xlsm","csv"]){
  const data=workbook(false,type);
  const sheet=type==="csv"?"Sheet1":"Sample";
  assert.deepEqual(validateRevisionFile(data,"A-01."+type,{...p,sourceSheet:sheet}),after);
}
const data=Buffer.from(JSON.stringify({partNumber,Measured_Date:day,elements:Object.fromEntries(metals.map((m,i)=>[m,{rawPpm:after[i][0],rawSigma:"2",rawJudgement:"OK"}]))}));
assert.deepEqual(validateRevisionFile(data,"batch.json",{...p,sourceSheet:""}),after);
assert.throws(()=>validateRevisionFile(workbook(true),p.fileName,p),/중복/);
assert.throws(()=>validateRevisionFile(bytes,"A-02.xlsx",p),/파일명.*품번/);
assert.throws(()=>validateRevisionFile(bytes,p.fileName,{...p,measuredDate:"2025-11-16"}),/측정일/);
assert.throws(()=>validateRevisionFile(bytes,p.fileName,{...p,after:before}),/미리보기/);
function withSampleName(sampleName,label="Sample Name"){
  const book=XLSX.read(bytes,{type:"buffer"});
  XLSX.utils.sheet_add_aoa(book.Sheets.Sample,[[label,"",sampleName]],{origin:"A7"});
  return XLSX.write(book,{type:"buffer",bookType:"xlsx"});
}
assert.throws(()=>validateRevisionFile(withSampleName(""),"unrelated.xlsx",p),/품번을 찾지 못했습니다/);
assert.deepEqual(validateRevisionFile(withSampleName(""),"unrelated.xlsx",{...p,manualIdentityConfirmed:true}),after);
assert.deepEqual(validateRevisionFile(withSampleName("A - 01 (test)"),p.fileName,p),after);
assert.deepEqual(validateRevisionFile(withSampleName("A-1"),p.fileName,p),after);
assert.deepEqual(validateRevisionFile(withSampleName("A–01"),p.fileName,p),after);
assert.deepEqual(validateRevisionFile(withSampleName("a_1"),"A1_report.xlsx",p),after);
assert.deepEqual(validateRevisionFile(withSampleName("A01"),"R2026_any-name.xlsx",p),after);
assert.throws(()=>validateRevisionFile(withSampleName("A–02"),p.fileName,p),/품번/);
assert.throws(()=>validateRevisionFile(withSampleName("A-02"),p.fileName,p),/품번/);
assert.throws(()=>validateRevisionFile(withSampleName("A-02","PartNo."),p.fileName,p),/품번/);
assert.throws(()=>validateRevisionFile(Buffer.from("invalid workbook"),p.fileName,p));
assert.throws(()=>validateRevisionFile(Buffer.from("{invalid json"),"A-01.json",p));
for(const [address,valueIndex] of [["B2",0],["B3",1]]){
  const book=XLSX.read(bytes,{type:"buffer"});
  book.Sheets.Sample[address]={t:"s",v:"-"};
  const missing=XLSX.write(book,{type:"buffer",bookType:"xlsx"});
  const missingAfter=structuredClone(after);
  missingAfter[0][valueIndex]="-";
  assert.throws(()=>validateRevisionFile(missing,p.fileName,{...p,after:missingAfter}),/Pb/);
}

function fake(content=bytes,hasLinks=true){
  const row=(id,fields)=>({id,eTag:"v1",fields});
  const lists={
    XRF_Items:[row("item",{Title:itemId,field_1:partNumber,field_9:"ExistingActive"})],
    XRF_Measurements:[row("m",{Title:id,field_1:itemId,field_3:"Periodic",field_4:1,Measured_Date:day,
      field_6:p.previousName,field_7:"old [[MXKPCS:Period_No=1]]",Source_File_ID:"old",Source_File_URL:"old-url"}),
      ...["R","P2","P3"].map(k=>row(k,{Title:k,field_1:itemId,field_3:k==="R"?"Initial":"Periodic",field_6:k+".xls"}))],
    XRF_ElementResults:[...metals.map((code,i)=>row("e"+i,{Title:id,field_1:code,field_2:before[i][0],field_3:"1",field_4:"OK"})),
      ...["R","P2","P3"].flatMap(k=>metals.map(c=>row(k+c,{Title:k,field_1:c,field_2:"15"})))],
    XRF_PrecisionAnalyses:[],XRF_PrecisionExceptions:[],XRF_Requests:[]};
  const root={id:"root",name:id,folder:{}};
  const files=[root,{id:"old",name:"old.xls",file:{},size:40,parentReference:{id:"root"},eTag:"etag",webUrl:"old-url"}];
  const writes=[],backups=[];
  const clone=o=>structuredClone(o);
  let failAt=null;
  const m={...base,graphRoot:"https://graph.invalid",verifyPrecisionHandoffPassword:v=>v==="fake",
    precisionDriveId:async()=>"drive",listUrl:(_,list)=>"https://graph.invalid/"+list,
    validateUploadSessionUrl:u=>u,namedDriveFolder:async()=>root,readList:async(_,k)=>clone(lists[k]),
    graphGetAll:async()=>["field_6","field_7",...(hasLinks?["Source_File_ID","Source_File_URL"]:[])].map(name=>({name})),
    findListItem:async(_,k,rid)=>clone(lists[k].find(x=>x.id===rid)),
    reportFiles:async()=>clone(files.filter(f=>f.file&&f.parentReference.id==="root").map(item=>({
      item,folderId:"root",folderKind:"source",metadata:base.precisionFileMetadata(item,"source")}))),
    fetchWithRetry:async(input,{method="GET",body,headers})=>{
      const path=new URL(input).pathname;
      const data=body?JSON.parse(body):null;
      const parts=path.split("/");
      const fid=parts[parts.indexOf("items")+1].replace(/:$/,"");
      const item=files.find(f=>f.id===fid);
      if(method!=="GET") writes.push([method,path]);
      if(path.endsWith("/createUploadSession")) return Response.json({uploadUrl:"https://mock.invalid/"});
      if(path.endsWith("/before.json:/content")){backups.push(data); return Response.json({size:100});}
      if(path.endsWith("/children")){
        if(files.some(x=>x.name===data.name)) throw new Error("locked");
        const folder={id:"folder"+files.length,name:data.name,folder:{},parentReference:{id:fid},eTag:"tag"};
        files.push(folder);
        return Response.json(folder);
      }
      if(path.endsWith("/fields")){
        const target=lists[parts[1]].find(r=>r.id===fid);
        assert.equal(headers["If-Match"],target.eTag);
        if(failAt===fid) throw Error("write interrupted");
        Object.assign(target.fields,data);target.eTag+="a";
        return Response.json(target.fields);
      }
      if(path.endsWith("/content")) return new Response(content);
      assert(item,path);
      if(method==="PATCH"){
        if(failAt==="archive" && data.name==="Upload")throw Error("archive unavailable");
        assert.equal(headers["If-Match"],item.eTag);
        Object.assign(item,data);
        item.eTag+="b";
      }
      return Response.json(item);
    }
  };
  const call=(a,d)=>handleRevision(m,"test","token",a,d);
  async function start(payload=p){
    const {stageId}=await call("beginXrfRevision",payload);
    files.push({id:"incoming",name:payload.fileName,size:payload.size,file:{},parentReference:{id:stageId},webUrl:"new-url",eTag:"v1"});
    return {...payload,stageId,driveItemId:"incoming"};
  }
  return {lists,files,writes,backups,start,finish:d=>call("finishXrfRevision",d),fail:at=>{failAt=at;}};
}

{
  const db=fake();
  db.lists.XRF_Items.push({id:"other",eTag:"v1",fields:{Title:"ITEM_OTHER",field_1:"a1",field_9:"ExistingActive"}});
  await assert.rejects(()=>db.start(),/품번.*중복/);
  assert.deepEqual(db.writes,[]);
}
{
  const db=fake();
  db.lists.XRF_Items.push({id:"other",eTag:"v1",fields:{Title:"ITEM_OTHER",field_1:"B-02",field_9:"ExistingActive"}});
  const draft=await db.start({...p,fileName:"report_B02_final.xlsx",partNumbers:[]});
  await assert.rejects(()=>db.finish(draft),/파일명.*B02/);
  assert.equal(db.backups.length,0);
  assert.equal(db.files.find(file=>file.id==="old").parentReference.id,"root");
}
{
  const content=withSampleName("");
  const db=fake(content);
  const draft=await db.start({...p,fileName:"arbitrary.xlsx",size:content.length});
  await assert.rejects(()=>db.finish(draft),/품번을 찾지 못했습니다/);
  assert.equal(db.backups.length,0);
  assert.equal(db.files.find(file=>file.id==="old").parentReference.id,"root");
}
{
  const content=withSampleName("");
  const db=fake(content);
  const draft=await db.start({...p,fileName:"arbitrary.xlsx",size:content.length,manualIdentityConfirmed:true});
  await db.finish(draft);
  assert.equal(db.backups[0].manualIdentityConfirmed,true);
}
{
  const content=withSampleName("");
  const db=fake(content);
  db.lists.XRF_Items.push({id:"other",eTag:"v1",fields:{Title:"ITEM_OTHER",field_1:"B-02",field_9:"ExistingActive"}});
  const draft=await db.start({...p,fileName:"A01_B02.xlsx",size:content.length,manualIdentityConfirmed:true});
  await assert.rejects(()=>db.finish(draft),/서로 다른 품번/);
  assert.equal(db.backups.length,0);
}

{
  const db=fake(),original=structuredClone(db.lists);
  const draft=await db.start();
  const result=await db.finish(draft);
  assert.equal(result.changed,true);
  assert.equal(db.backups.length,1);
  assert.deepEqual(db.backups[0].before,before);
  assert.equal(db.lists.XRF_Measurements.length,4);
  assert.equal(db.lists.XRF_ElementResults.length,24);
  const target=db.lists.XRF_Measurements[0];
  assert.deepEqual(target.fields,{...original.XRF_Measurements[0].fields,field_6:p.fileName,
    field_7:"Sample [[MXKPCS:Period_No=1]]",Source_File_ID:"incoming",Source_File_URL:"new-url"});
  assert.equal(target.id,"m");
  for(const [i,row] of db.lists.XRF_ElementResults.slice(0,6).entries()){
    assert.equal(row.id,"e"+i);
    assert.deepEqual(row.fields,{Title:id,field_1:metals[i],field_2:after[i][0],field_3:"2",field_4:"OK"});
  }
  assert.deepEqual(db.lists.XRF_Measurements.slice(1),original.XRF_Measurements.slice(1));
  assert.deepEqual(db.lists.XRF_ElementResults.slice(6),original.XRF_ElementResults.slice(6));
  assert.deepEqual(db.lists.XRF_Items,original.XRF_Items);
  assert.equal(db.files.find(f=>f.id==="incoming").parentReference.id,"root");
  assert.notEqual(db.files.find(f=>f.id==="old").parentReference.id,"root");
  await assert.rejects(()=>db.finish(draft),/임시 파일/);
}
{
  const db=fake();
  const draft=await db.start();
  db.lists.XRF_ElementResults[0].fields.field_2="555";
  await assert.rejects(()=>db.finish(draft),/변경/);
  assert.equal(db.lists.XRF_ElementResults[0].fields.field_2,"555");
  assert.equal(db.backups.length,0);
}
{
  const db=fake();
  db.lists.XRF_Measurements[0].fields.field_3="Initial";
  for(const [i,el] of db.lists.XRF_ElementResults.slice(0,6).entries()){
    [el.fields.field_2,el.fields.field_3,el.fields.field_4]=after[i];
  }
  const old=structuredClone(db.lists.XRF_ElementResults);
  const draft=await db.start({...p,before:after});
  assert.equal((await db.finish(draft)).changed,false);
  assert.deepEqual(db.lists.XRF_ElementResults,old);
}
{
  const db=fake();
  db.files.splice(1,1);
  delete db.lists.XRF_Measurements[0].fields.Source_File_ID;
  const draft=await db.start({...p,previousId:""});
  assert.equal((await db.finish(draft)).fileId,"incoming");
  assert.equal(db.backups[0].previousFile,null);
}
// Filename already saved, no linked file. Preserve the original timestamp, period and all six results.
for (const serial of [46314,46315]){
  const content=workbook(false,"xls",serial);
  const db=fake(content);
  db.files.splice(1,1);
  const header=db.lists.XRF_Measurements[0].fields;
  const name="A-01.xls";
  const timestamp="2026-10-19T04:00:00Z";
  header.Measured_Date=timestamp;
  header.field_6=name;
  header.field_7="Sample [[MXKPCS:Period_No=3]]";
  delete header.Source_File_ID;
  delete header.Source_File_URL;
  for(const [i,row] of db.lists.XRF_ElementResults.slice(0,6).entries()){
    [row.fields.field_2,row.fields.field_3,row.fields.field_4]=after[i];
  }
  const original=structuredClone(db.lists);
  const draft=await db.start({...p,periodNo:3,before:after,previousId:"",previousName:name,fileName:name,
    measuredDate:timestamp.slice(0,10),size:content.length});
  if(serial===46314){
    assert.equal((await db.finish(draft)).changed,false);
    assert.equal(header.Source_File_ID,"incoming");
    assert.equal(header.Measured_Date,timestamp);
    assert.equal(header.field_7,original.XRF_Measurements[0].fields.field_7);
    assert.deepEqual(db.lists.XRF_ElementResults,original.XRF_ElementResults);
  }else{
    await assert.rejects(()=>db.finish(draft),/측정일/);
    assert.deepEqual(db.lists,original);
  }
}
for (const dateOnly of [true,false]){
  const correctedDate="2025-12-01";
  const content=workbook(false,"xls",correctedDate);
  const db=fake(content);
  if(dateOnly) for(const [i,r] of db.lists.XRF_ElementResults.slice(0,6).entries()){
    [r.fields.field_2,r.fields.field_3,r.fields.field_4]=after[i];
  }
  const initial=structuredClone(db.lists);
  const payload={...p,previousDate:day,measuredDate:correctedDate,fileName:"A-01.xls",size:content.length,before:dateOnly?after:before};
  const draft=await db.start(payload);
  const result=await db.finish(draft);
  assert.equal(result.dateChanged,true);
  assert.equal(result.changed,true);
  assert.equal(db.backups[0].previousDate,day);
  assert.equal(db.backups[0].measuredDate,correctedDate);
  const h=db.lists.XRF_Measurements[0].fields;
  assert.equal(h.Measured_Date,correctedDate);
  assert.equal(h.Title,id);
  assert.equal(h.field_7,"Sample [[MXKPCS:Period_No=1]]");
  assert.deepEqual(db.lists.XRF_Measurements.slice(1),initial.XRF_Measurements.slice(1));
  if(dateOnly)assert.deepEqual(db.lists.XRF_ElementResults,initial.XRF_ElementResults);
  await assert.rejects(()=>db.start(payload),/버전/);
  await assert.rejects(()=>db.start({...payload,previousVersion:null}),/측정일/);
}
{
  const db=fake();
  db.lists.XRF_Measurements[1].fields.Measured_Date="2025-01-01";
  db.lists.XRF_Measurements[2].fields.Measured_Date="2025-11-20";
  db.lists.XRF_Measurements[3].fields.Measured_Date="2025-11-25";
  const original=structuredClone(db.lists);
  await assert.rejects(()=>db.start({...p,previousDate:day,measuredDate:"2025-12-01"}),/최신 측정/);
  assert.deepEqual(db.lists,original);
  assert.deepEqual(db.writes,[]);
}
{
  const db=fake();
  db.lists.XRF_Measurements[1].fields.Measured_Date="2025-01-01";
  db.lists.XRF_Measurements[2].fields.Measured_Date="2025-11-10";
  db.lists.XRF_Measurements[3].fields.Measured_Date=day;
  await assert.rejects(()=>db.start({...p,previousDate:day,measuredDate:"2025-11-16"}),/최신 측정/);
  assert.deepEqual(db.writes,[]);
}
for(const scenario of [
  {second:"2025-11-20",third:"2025-11-25",corrected:"2025-11-24"},
  {second:"2025-11-10",third:"2025-11-12",corrected:"2025-12-01"},
]){
  const content=workbook(false,"xlsx",scenario.corrected);
  const db=fake(content);
  db.lists.XRF_Measurements[1].fields.Measured_Date="2025-01-01";
  db.lists.XRF_Measurements[2].fields.Measured_Date=scenario.second;
  db.lists.XRF_Measurements[3].fields.Measured_Date=scenario.third;
  const otherMeasurements=structuredClone(db.lists.XRF_Measurements.slice(1));
  const draft=await db.start({...p,previousDate:day,measuredDate:scenario.corrected,size:content.length});
  assert.equal((await db.finish(draft)).dateChanged,true);
  assert.equal(db.lists.XRF_Measurements[0].fields.Measured_Date,scenario.corrected);
  assert.deepEqual(db.lists.XRF_Measurements.slice(1),otherMeasurements);
}
{
  const old={Measured_Date:day,field_7:"old",field_3:"Periodic"};
  const sheet=revisionSheet(old,{sourceSheet:"Report",measuredDate:"2025-10-01"});
  assert.equal(sheet,"Report [[MXKPCS:Schedule_Date="+day+"]]");
  assert.equal(revisionSheet({...old,field_7:sheet,Measured_Date:"2025-10-01"},{sourceSheet:"Report",measuredDate:"2025-11-01"}),sheet);
  for(const measuredDate of ["2025-02-29","2099-02-03","bad","2025-11-02"]){
    const db=fake();
    db.lists.XRF_Measurements[1].fields.Measured_Date="2025-11-02";
    await assert.rejects(()=>db.start({...p,previousDate:day,measuredDate}));
    assert.deepEqual(db.writes,[]);
  }
}
for(const change of [
  db=>db.lists.XRF_Items[0].fields.field_9="ReplacedOld",
  db=>db.lists.XRF_Items[0].fields.field_9="Discontinued",
  db=>db.lists.XRF_Measurements[0].fields.field_3="Initial",
  db=>db.lists.XRF_Measurements[1].fields.field_5=id,
  db=>db.lists.XRF_PrecisionAnalyses.push({fields:{field_1:id}}),
  db=>db.lists.XRF_PrecisionExceptions.push({fields:{Measurement_ID:id}}),
  db=>db.lists.XRF_Requests.push({fields:{Before_Target_Snapshot_JSON:JSON.stringify({linkedMeasurementId:id})}}),
  db=>db.lists.XRF_ElementResults[1].fields.field_1="Pb",
  db=>db.lists.XRF_ElementResults.shift(),
  db=>db.lists.XRF_Measurements.push(db.lists.XRF_Measurements[0]),
  db=>db.lists.XRF_ElementResults[0].fields.field_2="777",
  db=>db.lists.XRF_Measurements[0].fields.Source_File_ID="unrelated",
  db=>db.lists.XRF_Measurements[0].eTag=null
]){
  const db=fake();change(db);
  await assert.rejects(()=>db.start());
  assert.deepEqual(db.writes,[]);
}
{
  const db=fake();
  const draft=await db.start();
  db.lists.XRF_Measurements[0].eTag="v2";
  await assert.rejects(()=>db.finish(draft),/버전/);
  assert.deepEqual(db.backups,[]);
  assert.equal(db.files.find(f=>f.id==="old").parentReference.id,"root");
}
for(const override of [{periodNo:2},{previousVersion:"v0"},{reason:" "},{adminPassword:"bad"},{measuredDate:"2025-12-01"},{itemId:"other"},{previousId:"bad"}]){
  const db=fake(); await assert.rejects(()=>db.start({...p,...override}));assert.deepEqual(db.writes,[]);
}
// Production has no optional link columns. Office files can change size while stored.
for(const scenario of ["metadata","truncated","differentDate"]){
  const corrected="2025-12-05";
  const content=workbook(false,"xls",scenario==="differentDate"?"2025-12-06":corrected);
  const db=fake(content,false);
  const header=db.lists.XRF_Measurements[0].fields;
  delete header.Source_File_ID;
  delete header.Source_File_URL;
  const original=structuredClone(db.lists);
  const draft=await db.start({...p,previousDate:day,measuredDate:corrected,fileName:"A-01.xls",size:content.length+8192});
  db.files.find(f=>f.id==="incoming").size=content.length+(scenario==="truncated"?1:0);
  if(scenario==="metadata"){
    const result=await db.finish(draft);
    assert.equal(result.dateChanged,true);
    assert.equal(header.Measured_Date,corrected);
    assert.equal(header.field_6,"A-01.xls");
    assert(!("Source_File_ID" in header || "Source_File_URL" in header));
  }else{
    await assert.rejects(()=>db.finish(draft),scenario==="truncated"?/온전히/:/측정일/);
    assert.deepEqual(db.lists,original);
    assert.deepEqual(db.backups,[]);
  }
}
// A failure after the date and all six elements have been written must restore the whole record.
for(const scenario of ["archive","stale","lock","before-initial","dependent"]){
  const measuredDate="2025-10-01";
  const content=workbook(false,"xlsx",measuredDate);
  const db=fake(content);
  const payload={...p,previousDate:day,measuredDate,size:content.length};
  if(scenario==="before-initial"){
    db.lists.XRF_Measurements[1].fields.Measured_Date="2025-10-02";
    await assert.rejects(()=>db.start(payload),/최초 측정일/);
    assert.deepEqual(db.writes,[]);
    continue;
  }
  const draft=await db.start(payload);
  if(scenario==="archive")db.fail("archive");
  if(scenario==="lock")db.files.push({name:"RevisionLock",id:"concurrent-lock",folder:{}});
  if(scenario==="stale")db.lists.XRF_Measurements[0].fields.Measured_Date="2025-11-12";
  if(scenario==="dependent")db.lists.XRF_PrecisionAnalyses.push({fields:{field_1:id}});
  const original=structuredClone(db.lists);
  await assert.rejects(()=>db.finish(draft),{archive:/archive unavailable/,lock:/locked/,stale:/측정일/,dependent:/정밀분석/}[scenario]);
  assert.equal(db.backups.length,scenario==="archive"?1:0);
  for(const table of Object.keys(original))assert.deepEqual(db.lists[table].map(r=>r.fields),original[table].map(r=>r.fields));
  assert.equal(db.files.find(f=>f.id==="old").parentReference.id,"root");
}
for(const fail of ["e0","e1","e2","e3","e4","e5","m"]){
  const db=fake();
  const old=structuredClone(db.lists);
  const draft=await db.start();
  db.fail(fail);
  await assert.rejects(()=>db.finish(draft),/RevisionLock/);
  for(const table of Object.keys(old)) assert.deepEqual(db.lists[table].map(r=>r.fields),old[table].map(r=>r.fields));
  assert.equal(db.files.find(f=>f.id==="old").parentReference.id,"root");
  assert(db.files.some(f=>f.name==="RevisionLock"));
}
console.log("XRF revision validation, isolation, backup, stale writes and rollback: PASS");
