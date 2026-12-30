import { randomUUID } from "node:crypto";
import { reportPartsMatch } from "./xrf-identity.js";
import { metals, requireMatch as check, validateRevisionFile } from "./xrf-input.js";

const text=v=>String(v??"").trim();
const uploadFolder=/^PendingImport_[\da-f-]{36}$/;
const office=/\.xls[xm]?$/i;

async function library(m,site,token){
  const drive=await m.precisionDriveId(site,token);
  const base=m.graphRoot+"/drives/"+encodeURIComponent(drive);
  const url=id=>base+"/items/"+encodeURIComponent(id);
  const request=async(path,method="GET",body,tag)=>{
    const response=await m.fetchWithRetry(path,{method,headers:m.graphHeaders(token,{
      "Content-Type":"application/json",...(tag?{"If-Match":tag}:{})
    }),...(body?{body:JSON.stringify(body)}:{})});
    return response.json();
  };
  return {drive,base,url,request};
}

export async function beginImport(m,site,token,p){
  const name=m.precisionUploadName("source",p.fileName);
  check(!/\.pdf$/i.test(name) && Number.isSafeInteger(p.size) && p.size>0 && p.size<=m.maxBytes,"원본 형식과 크기를 확인하세요.",400);
  const {drive,url,request}=await library(m,site,token);
  const folder=await m.namedDriveFolder(drive,"PendingImport_"+randomUUID(),token,true);
  const session=await request(url(folder.id)+":/"+encodeURIComponent(name)+":/createUploadSession","POST",
    {item:{name,"@microsoft.graph.conflictBehavior":"fail"}});
  return {stageId:folder.id,uploadUrl:m.validateUploadSessionUrl(session.uploadUrl),chunkBytes:m.chunkBytes,storedName:name};
}

export async function prepareImport(m,site,token,p,items){
  const {stageId,driveItemId,size,manualIdentityConfirmed}=p.importFile||{};
  check(stageId && driveItemId && Number.isSafeInteger(size) && size>0 && size<=m.maxBytes,
    "신규 보고서 원본이 없습니다. 새로고침 후 파일을 다시 선택하세요.");
  const name=m.precisionUploadName("source",p.sourceFileName);
  check(!/\.pdf$/i.test(name),"측정값을 읽을 수 있는 XRF 파일이 필요합니다.");
  const partNumbers=items.map(r=>text(r.fields.field_1)).filter(Boolean);
  check(!items.some(r=>r.fields.Title!==p.itemId && reportPartsMatch(r.fields.field_1,p.partNumber)),
    "동일하게 인식되는 등록 품번이 있습니다. 품목을 확인하세요.");
  const {drive,base,url,request}=await library(m,site,token);
  const [root,stage,file]=await Promise.all([request(base+"/root"),request(url(stageId)),request(url(driveItemId))]);
  check(root.id && stage.folder && stage.id===stageId && uploadFolder.test(stage.name) && stage.parentReference?.id===root.id &&
    stage.folder.childCount===1 && file.parentReference?.id===stageId && file.id===driveItemId,
    "신규 보고서의 임시 보관 위치를 확인할 수 없습니다.");
  const date=text(p.measuredDate);
  check(date && date<=new Date(Date.now()+9*3600000).toISOString().slice(0,10),"미래 날짜로 저장할 수 없습니다.");
  const after=metals.map(code=>{
    const f=m.rawElementFields("",code,p.elements?.[code]||{});
    return [f.field_2,f.field_3,f.field_4].map(text);
  });
  const verify=async current=>{
    check(current.id===driveItemId && current.file && current.eTag && current.name===name &&
      current.size>0 && current.size<=m.maxBytes && (office.test(name)||current.size===size),"원본 파일을 다시 확인하세요.");
    const response=await m.fetchWithRetry(url(current.id)+"/content",{headers:m.graphHeaders(token,{"If-Match":current.eTag})});
    const bytes=Buffer.from(await response.arrayBuffer());
    check(bytes.length===current.size,"원본 파일 일부를 읽지 못했습니다.");
    validateRevisionFile(bytes,name,{after,measuredDate:date,partNumber:p.partNumber,partNumbers,
      sourceSheet:text(p.sourceSheet),manualIdentityConfirmed});
  };
  await verify(file);
  let active=null,renamed=false;
  const restore=async()=>{
    if(renamed){
      const current=await request(url(stageId));
      check(current.eTag && current.name===renamed && current.folder?.childCount===(manualIdentityConfirmed===true?2:1),
        "이동한 폴더의 상태를 확인하세요.");
      const old=await request(url(stageId),"PATCH",{name:stage.name},current.eTag);
      check(old.name===stage.name,"임시 폴더 복구에 실패했습니다.");
      renamed=false;
      return;
    }
    if(!active)return;
    const moved=await request(url(file.id),"PATCH",{parentReference:{id:stageId},name},active.eTag);
    check(moved.parentReference?.id===stageId,"원본 파일 복구 위치를 확인하세요.");
    active=null;
  };
  const publish=async id=>{
    const folderName=m.reportFolderName(id,"source");
    const existing=await m.reportFiles(drive,id,token);
    check(!existing.some(r=>r.metadata.kind==="source"),"이미 연결된 원본이 있습니다. 재첨부 기능을 사용하세요.");
    const target=await m.namedDriveFolder(drive,folderName,token,false);
    // The pending folder retains a receipt only when the user had to identify the report manually.
    if(manualIdentityConfirmed===true){
      const receipt=await request(url(stageId)+":/IdentityConfirmed.txt:/content","PUT",
        {measurementId:id,partNumber:p.partNumber,fileId:file.id,name,manualIdentityConfirmed:true,at:new Date().toISOString()});
      check(receipt.size>0,"직접 확인 기록을 남기지 못했습니다.");
    }
    let moved;
    if(!target){
      const ready=await request(url(stageId));
      check(ready.name===stage.name && ready.eTag && ready.folder?.childCount===(manualIdentityConfirmed===true?2:1),
        "임시 폴더가 변경되었습니다.");
      const result=await request(url(stageId),"PATCH",{name:folderName},ready.eTag);
      check(result.id===stageId && result.name===folderName,"원본 폴더 변경을 확인하세요.");
      renamed=folderName;
      moved=await request(url(file.id));
      check(moved.parentReference?.id===stageId,"원본 위치가 바뀌었습니다.");
    }else{
      // Existing empty measurement folders can be left by cancelled uploads.
      check(p.recoverOnly===true && target.folder?.childCount===0,"같은 측정 폴더가 이미 있습니다. 새로고침하세요.");
      moved=await request(url(file.id),"PATCH",{parentReference:{id:target.id},name},file.eTag);
      check(moved.id===file.id && moved.eTag && moved.parentReference?.id===target.id,"원본 이동 상태를 확인하세요.");
      active=moved;
    }
    await verify(moved);
    const files=await m.reportFiles(drive,id,token);
    const resolved=m.latestPrecisionFiles(files).source;
    check(files.filter(r=>r.metadata.kind==="source").length===1 && resolved?.id===file.id && resolved.name===name,
      "다른 원본이 동시에 연결되었습니다. 파일을 확인하세요.");
    return resolved;
  };
  return {publish,restore,after};
}

export async function linkMissingSource(m,site,token,p){
  const id=m.reportFolderName(p.measurementId,"source");
  const [measurements,items,elements]=await Promise.all(["XRF_Measurements","XRF_Items","XRF_ElementResults"].map(l=>m.readList(site,l,token)));
  const records=measurements.filter(r=>r.fields.Title===id);
  check(records.length===1 && records[0].eTag,"원본을 연결할 측정 건이 없거나 중복됩니다.");
  const row=records[0],h=row.fields;
  const related=items.filter(r=>r.fields.Title===h.field_1);
  check(related.length===1 && !h.Source_File_ID && !h.Source_File_URL,"기존 원본 연결을 검토하세요.");
  const item=related[0].fields;
  check(!["Discontinued","ReplacedOld","Cancelled"].includes(item.field_9),"종료된 품목은 조회만 가능합니다.");
  const rows=elements.filter(r=>r.fields.Title===id);
  check(rows.length===6,"기존 원소 결과 6건을 확인하세요.");
  const original={};
  for(const code of metals){
    const matches=rows.filter(r=>r.fields.field_1===code);
    check(matches.length===1,code+" 결과를 확인하세요.");
    const f=matches[0].fields;
    original[code]={rawPpm:f.field_2,rawSigma:f.field_3,rawJudgement:f.field_4};
  }
  const source=await prepareImport(m,site,token,{...p,recoverOnly:true,itemId:h.field_1,partNumber:item.field_1,
    measuredDate:text(h.Measured_Date).slice(0,10),elements:original},items);
  const table=m.listUrl(site,"XRF_Measurements");
  const cols=await m.graphGetAll(table+"/columns?$top=200",token);
  const has=k=>cols.some(c=>c.name===k);
  check(has("field_6"),"파일명 열을 찾을 수 없습니다.");
  let writing=false;
  try{
    const file=await source.publish(id);
    const updated=await m.readList(site,"XRF_ElementResults",token);
    check(rows.every(old=>old.eTag && updated.some(r=>r.id===old.id && r.eTag===old.eTag)),"기존 원소값이 변경되었습니다.");
    const fields={field_6:file.name};
    if(has("Source_File_ID"))fields.Source_File_ID=file.id;
    if(has("Source_File_URL"))fields.Source_File_URL=file.webUrl;
    writing=true;
    await m.fetchWithRetry(table+"/items/"+encodeURIComponent(row.id)+"/fields",{method:"PATCH",
      headers:m.graphHeaders(token,{"Content-Type":"application/json","If-Match":row.eTag}),body:JSON.stringify(fields)});
    const saved=await m.findListItem(site,"XRF_Measurements",row.id,token);
    check(Object.entries(fields).every(([k,v])=>saved?.fields[k]===v),"원본 연결 검증 실패");
    return file;
  }catch(error){
    if(writing && error.status!==412)throw new Error(id+" 원본 연결 상태 확인이 필요합니다. 다시 첨부하기 전에 새로고침하세요.");
    await source.restore();
    throw error;
  }
}
