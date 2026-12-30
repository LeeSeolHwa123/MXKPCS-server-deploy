import { randomUUID } from "node:crypto";
import { metals, requireMatch as check, validateRevisionFile } from "./xrf-input.js";
import { reportPartsMatch } from "./xrf-identity.js";

const text=v=>String(v??"").trim();
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const dateKey=v=>text(v).slice(0,10);
const scheduleMarker=/\[\[MXKPCS:Schedule_Date=(\d{4}-\d\d-\d\d)\]\]/i;
const periodMarker=/\[\[MXKPCS:Period_No=\d+\]\]$/i;

// For older records only, the date used for scheduling and the corrected test date may differ.
export function revisionSheet(h,p){
  const original=text(h.field_7);
  const period=original.match(periodMarker)?.[0];
  const oldSchedule=original.match(scheduleMarker)?.[1];
  const usesDate=h.field_3==="Initial" || (!period && !Number(h.Period_No));
  const anchor=oldSchedule || (usesDate && p.measuredDate!==dateKey(h.Measured_Date) ? dateKey(h.Measured_Date) : "");
  const sheet=p.sourceSheet || original.replace(periodMarker,"").replace(scheduleMarker,"").trim();
  const updated=[sheet,anchor && "[[MXKPCS:Schedule_Date="+anchor+"]]",period].filter(Boolean).join(" ");
  check(updated.length<=255,"시트 이름과 회차 정보를 저장할 수 없습니다.");
  return updated||null;
}
const one=(rows,test,label)=>{
  const matches=rows.filter(r=>test(r.fields));
  check(matches.length===1,label+" 데이터가 없거나 중복됩니다.");
  return matches[0];
};

export async function inspectTarget(m,site,token,p) {
  const [items,measurements,results,precision,exceptions,requests]=await Promise.all(
    ["XRF_Items","XRF_Measurements","XRF_ElementResults","XRF_PrecisionAnalyses","XRF_PrecisionExceptions","XRF_Requests"]
      .map(list=>m.readList(site,list,token)));
  const id=p.measurementId;
  const header=one(measurements,f=>f.Title===id,"측정");
  const h=header.fields;
  check(!p.previousVersion || header.eTag===p.previousVersion,"측정 버전이 변경되었습니다. 새로고침하세요.");
  const recordedPeriod=text(h.Period_No) || text(h.field_7).match(/\[\[MXKPCS:Period_No=(\d+)\]\]$/i)?.[1];
  if(p.periodNo!=null && recordedPeriod!=null){
    check(Number(recordedPeriod)===p.periodNo,"선택한 회차와 저장된 회차가 일치하지 않습니다.");
  }
  const item=one(items,f=>f.Title===h.field_1,"품목").fields;
  const ambiguous=items.filter(row=>row.fields.Title!==h.field_1 && reportPartsMatch(row.fields.field_1,item.field_1));
  check(!ambiguous.length,`품번 정규화 중복: ${item.field_1}, ${ambiguous.map(row=>text(row.fields.field_1)).join(", ")}. 품목 식별을 확인하세요.`);
  const previous=p.previousDate??p.measuredDate;
  check(h.field_1===p.itemId && item.field_1===p.partNumber && dateKey(h.Measured_Date)===previous,
    "품목 또는 측정일이 변경되었습니다. 새로고침하세요.");
  const dateChanged=previous!==p.measuredDate;
  if(dateChanged){
    const date=p.measuredDate;
    const day=new Date(date+"T00:00:00Z");
    const today=new Date(Date.now()+9*3600000).toISOString().slice(0,10);
    check(/^20\d\d-\d\d-\d\d$/.test(date) && Number.isFinite(+day) && dateKey(day.toISOString())===date && date<=today,
      "보고서 측정일이 올바르지 않거나 미래입니다.");
    const others=measurements.map(r=>r.fields).filter(f=>f.field_1===h.field_1 && f.Title!==id);
    check(h.field_3==="Initial" || h.field_3==="Periodic","재측정 연결 건은 측정일을 별도 검토하세요.");
    check(!h.field_5 && !others.some(f=>f.field_5===id),"재측정 연결 건은 측정일을 별도 검토하세요.");
    check(!others.some(f=>dateKey(f.Measured_Date)===date),"같은 품목에 해당 날짜의 측정이 이미 있습니다.");
    const sortKey=(fields,measuredDate=dateKey(fields.Measured_Date))=>
      `${measuredDate}|${text(fields.Title)}|${String(Number(fields.field_4||1)).padStart(3,"0")}`;
    const latestOther=others.map(fields=>sortKey(fields)).sort().at(-1)||"";
    check(!latestOther || sortKey(h)>=latestOther || (date<latestOther.slice(0,10) && sortKey(h,date)<=latestOther),
      "이 측정일로 바꾸면 과거 회차가 최신 측정이 됩니다. 측정일과 회차를 별도 확인하세요.");
    if(h.field_3==="Initial"){
      check(!others.some(f=>dateKey(f.Measured_Date)<date),"최초 측정일이 후속 측정일보다 늦습니다.");
    }else{
      check(!others.some(f=>f.field_3==="Initial" && dateKey(f.Measured_Date)>date),"최초 측정일보다 앞선 날짜입니다.");
    }
    revisionSheet(h,p);
  }
  check(!["Discontinued","ReplacedOld","Cancelled"].includes(text(item.field_9)),"종료된 품목은 조회만 가능합니다.");
  const rows=results.filter(r=>r.fields.Title===id);
  check(rows.length===6,"원소 결과가 정확히 6건이어야 합니다.");
  const elements=metals.map(code=>one(rows,f=>f.field_1===code,code));
  const before=elements.map(({fields:f})=>[f.field_2,f.field_3,f.field_4].map(text));
  check(same(before,p.before) && text(h.field_6)===text(p.previousName),"기존 결과 또는 파일명이 변경되었습니다. 새로고침하세요.");
  const valuesChanged=!same(before,p.after);
  const changed=dateChanged || valuesChanged;
  if (valuesChanged) {
    check(h.field_3==="Periodic" && !h.field_5 && !measurements.some(r=>r.fields.field_5===id),
      "최초 측정 및 재측정 연결 건은 동일한 값의 파일만 연결할 수 있습니다.");
  }
  if (changed) {
    check(!precision.some(r=>r.fields.field_1===id) && !exceptions.some(r=>r.fields.Measurement_ID===id)
      && !requests.some(r=>text(r.fields.Before_Target_Snapshot_JSON).includes('"'+id+'"')),
      "정밀분석·예외·대체 이력이 연결된 결과는 먼저 별도 검토하세요.");
  }
  check(header.eTag && elements.every(r=>r.eTag),"버전 정보가 없어 변경할 수 없습니다.");
  return {header,elements,before,changed,dateChanged,partNumbers:items.map(row=>text(row.fields.field_1)).filter(Boolean)};
}

export async function handleRevision(m,site,token,action,p) {
  check(m.verifyPrecisionHandoffPassword(p.adminPassword),"관리자 인증에 실패했습니다.",403);
  const id=p.measurementId;
  const folderName=m.reportFolderName(id,"source");
  const name=m.precisionUploadName("source",p.fileName);
  check(!/\.pdf$/i.test(name) && text(p.reason) && text(p.reason).length<=300,"교체 사유와 XRF 원본 형식을 확인하세요.",400);
  check(Number.isSafeInteger(p.size) && p.size>0 && p.size<=m.maxBytes,"파일 크기를 확인하세요.",400);
  const drive=await m.precisionDriveId(site,token);
  const base=m.graphRoot+"/drives/"+encodeURIComponent(drive)+"/items/";
  const url=id=>base+encodeURIComponent(id);
  const request=async(path,method="GET",body,tag)=>{
    const response=await m.fetchWithRetry(path,{method,headers:m.graphHeaders(token,{
      "Content-Type":"application/json",...(tag?{"If-Match":tag}:{})
    }),...(body?{body:JSON.stringify(body)}:{})});
    return response.json();
  };
  const createFolder=(parent,name)=>request(url(parent)+"/children","POST",{name,folder:{},"@microsoft.graph.conflictBehavior":"fail"});
  const verifyCurrent=async header=>{
    const files=await m.reportFiles(drive,id,token);
    const active=m.latestPrecisionFiles(files).source;
    check((active?.id||"")===(p.previousId||""),"연결된 원본 파일이 바뀌었습니다. 다시 조회하세요.");
    check(!active || active.name===p.previousName || !p.previousName,"원본 연결이 DB와 다릅니다. 별도 확인이 필요합니다.");
    check(!header.fields.Source_File_ID || header.fields.Source_File_ID===active?.id,
      "저장된 원본 ID와 실제 파일이 일치하지 않습니다. 별도 확인이 필요합니다.");
    return files.find(r=>r.item.id===active?.id);
  };
  if (action==="beginXrfRevision") {
    const snapshot=await inspectTarget(m,site,token,p);
    await verifyCurrent(snapshot.header);
    const parent=await m.namedDriveFolder(drive,folderName,token,true);
    const stage=await createFolder(parent.id,"Pending_"+randomUUID());
    const response=await request(url(stage.id)+":/"+encodeURIComponent(name)+":/createUploadSession","POST",
      {item:{name,"@microsoft.graph.conflictBehavior":"fail"}});
    return {uploadUrl:m.validateUploadSessionUrl(response.uploadUrl),chunkBytes:m.chunkBytes,storedName:name,stageId:stage.id};
  }

  const parent=await m.namedDriveFolder(drive,folderName,token);
  check(parent && p.stageId && p.driveItemId,"임시 파일 정보가 없습니다.");
  const [stage,incoming]=await Promise.all([request(url(p.stageId)),request(url(p.driveItemId))]);
  check(stage.folder && stage.parentReference?.id===parent.id && /^Pending_[\da-f-]{36}$/.test(stage.name)
    && incoming.file && incoming.parentReference?.id===stage.id && incoming.name===name
    && incoming.eTag,"대상 폴더 또는 임시 파일이 일치하지 않습니다.");
  // SharePoint can rewrite Office metadata. Validate the stored workbook itself at both locations.
  const verifyStored=async (file,partNumbers)=>{
    const office=/\.xls[xm]?$/i.test(name);
    check(file.eTag && Number.isSafeInteger(file.size) && file.size>0 && file.size<=m.maxBytes &&
      (office || file.size===p.size),"저장된 파일 크기 또는 버전을 확인하세요.");
    const response=await m.fetchWithRetry(url(file.id)+"/content",{headers:m.graphHeaders(token,{"If-Match":file.eTag})});
    const bytes=Buffer.from(await response.arrayBuffer());
    check(bytes.length===file.size,"저장된 파일을 온전히 읽지 못했습니다.");
    return validateRevisionFile(bytes,name,{...p,partNumbers});
  };
  const preliminary=await inspectTarget(m,site,token,p);
  const after=await verifyStored(incoming,preliminary.partNumbers);
  // A fixed-name folder serializes revisions of one measurement, including across server instances.
  const lock=await createFolder(parent.id,"RevisionLock");
  const undo=[];
  const tagOf=row=>row.eTag||row["@odata.etag"];
  const move=async(file,parentId,newName)=>{
    check(tagOf(file),"파일 버전을 확인할 수 없습니다.");
    const body={name:newName,...(parentId?{parentReference:{id:parentId}}:{})};
    const moved=await request(url(file.id),"PATCH",body,tagOf(file));
    check(moved.id===file.id && moved.name===newName && (!parentId || moved.parentReference?.id===parentId),"파일 이동 확인 실패");
    return moved;
  };
  const patch=async(list,row,fields)=>{
    const target=m.listUrl(site,list)+"/items/"+encodeURIComponent(row.id)+"/fields";
    check(row.eTag,"변경할 행의 버전이 없습니다.");
    await request(target,"PATCH",fields,row.eTag);
    const verified=await m.findListItem(site,list,row.id,token);
    check(verified?.eTag && Object.keys(fields).every(k=>k==="Measured_Date"
      ? dateKey(verified.fields[k])===dateKey(fields[k])
      : text(verified.fields[k])===text(fields[k])),"저장값 검증 실패");
    return verified;
  };
  let writing=false;
  const update=async(list,row,fields)=>{
    const old=Object.fromEntries(Object.keys(fields).map(k=>[k,row.fields[k]??null]));
    writing=true;
    const updated=await patch(list,row,fields);
    undo.push(()=>patch(list,updated,old));
    writing=false;
  };
  const changeFile=async(file,target,oldParent)=>{
    writing=true;
    const moved=await move(file,target,file.name);
    undo.push(()=>move(moved,oldParent,file.name));
    writing=false;
    return moved;
  };
  let outcome="Cancelled";
  try {
    const snapshot=await inspectTarget(m,site,token,p);
    const {header,elements,before,changed,dateChanged}=snapshot;
    const old=await verifyCurrent(header);
    const cols=await m.graphGetAll(m.listUrl(site,"XRF_Measurements")+"/columns?$top=200",token);
    const fields=new Set(cols.map(c=>c.name));
    check(fields.has("field_6") && fields.has("field_7"),"원본 파일 열을 확인할 수 없습니다.");
    const backup={measurementId:id,at:new Date().toISOString(),reason:text(p.reason),manualIdentityConfirmed:p.manualIdentityConfirmed===true,header,
      elements,before,after,previousDate:dateKey(header.fields.Measured_Date),measuredDate:p.measuredDate,
      previousFile:old?{id:old.item.id,name:old.item.name,folder:old.folderId}:null,
      newFile:{id:incoming.id,name,uploadBytes:p.size,storedBytes:incoming.size}};
    const saved=await request(url(lock.id)+":/before.json:/content","PUT",backup);
    check(saved?.size>0,"수정 전 백업을 만들지 못했습니다.");
    if (old) {
      const archive=await createFolder(lock.id,"Original");
      await changeFile(old.item,archive.id,old.folderId);
    }
    const current=await changeFile(incoming,parent.id,stage.id);
    check(current.webUrl,"원본 파일 연결을 확인할 수 없습니다.");
    await verifyStored(current,snapshot.partNumbers);
    for (let i=0;i<6;i++) {
      if (!same(before[i],after[i])) {
        const [field_2,field_3,field_4]=after[i];
        await update("XRF_ElementResults",elements[i],{field_2,field_3,field_4});
      }
    }
    const headerPatch={field_6:name,field_7:revisionSheet(header.fields,p)};
    if (dateChanged) headerPatch.Measured_Date=p.measuredDate;
    if (fields.has("Source_File_ID")) headerPatch.Source_File_ID=current.id;
    if (fields.has("Source_File_URL")) headerPatch.Source_File_URL=current.webUrl;
    await update("XRF_Measurements",header,headerPatch);
    const final=await inspectTarget(m,site,token,{...p,previousVersion:null,previousDate:p.measuredDate,before:after,previousName:name});
    const resolved=m.latestPrecisionFiles(await m.reportFiles(drive,id,token)).source;
    check(resolved?.id===current.id && resolved.name===name,"교체 후 원본 연결 검증에 실패했습니다.");
    check(final.header.id===header.id && final.elements.every((e,i)=>e.id===elements[i].id),"수정 후 행 ID가 일치하지 않습니다.");
    await move(await request(url(stage.id)),lock.id,"Upload");
    outcome="Revision";
    return {measurementId:id,fileId:current.id,changed,dateChanged,measuredDate:p.measuredDate};
  } catch (error) {
    let incomplete=writing;
    for (const restore of undo.reverse()) {
      try { await restore(); } catch { incomplete=true; }
    }
    if (incomplete) {
      outcome="CHECK";
      throw new Error("저장 상태를 확인할 수 없어 추가 교체를 잠갔습니다. RevisionLock 백업과 DB를 대조하세요.");
    }
    outcome="RolledBack";
    throw error;
  } finally {
    if (outcome!=="CHECK") {
      try { await move(await request(url(lock.id)),null,outcome+"_"+stage.name.slice(8)); }
      catch { throw new Error("교체 잠금 해제 실패. 재시도 전 원본과 RevisionLock 기록을 확인하세요."); }
    }
  }
}
