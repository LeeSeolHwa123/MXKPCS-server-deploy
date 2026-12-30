// Run only after the site can read both old and new folders. No public API for this operation.
import {mkdir,writeFile,appendFile} from "node:fs/promises";
import {pathToFileURL} from "node:url";
import path from "node:path";
import {reportMaintenance as api} from "../api/xrf-sharepoint.js";

export function planReportFolder(folder, children, roots, measurements, precision){
  const skip=reason=>({action:"skip",reason});
  if(!folder?.folder || !folder.name.startsWith("PREC_")) return skip("other");
  const id=folder.name.slice(5);
  const matches=measurements.filter(r=>r.fields.Title===id);
  if(!/^[a-z0-9_-]{1,120}$/i.test(id)||matches.length!==1) return skip("ambiguous-measurement");
  if(roots.some(x=>x.name.toLowerCase()===id.toLowerCase())) return skip("destination-exists");
  const [source]=children;
  if(children.length!==1 || !source?.file || !source.size || !source.eTag || !folder.eTag ||
    source.parentReference?.id!==folder.id) return skip("mixed-or-empty");
  const metadata=api.precisionFileMetadata(source,"report");
  if(metadata?.kind!=="source") return skip("precision-or-unknown");
  const row=matches[0];
  if(!row.eTag || row.fields.field_6!==metadata.name ||
     (row.fields.Source_File_ID && row.fields.Source_File_ID!==source.id)) return skip("file-link-mismatch");
  if(precision.some(r=>r.fields.field_1===id && (r.fields.field_5 || r.fields.Report_File_ID))) return skip("precision-link");
  try{api.precisionUploadName("source",metadata.name);}catch{return skip("invalid-name");}
  return {action:"rename",id,row,folder,source,name:metadata.name};
}

export async function migrateReports({apply=false,namesOnly=true,api:m=api,log}){
  const token=await m.acquireGraphToken(),site=m.siteId;
  const drive=await m.precisionDriveId(site,token);
  const root=m.graphRoot+"/drives/"+encodeURIComponent(drive);
  const itemUrl=id=>root+"/items/"+encodeURIComponent(id);
  const children=id=>m.graphGetAll((id?itemUrl(id):root+"/root")+"/children?$top=200",token);
  const [measurements,precision,roots]=await Promise.all([
    m.readList(site,"XRF_Measurements",token),m.readList(site,"XRF_PrecisionAnalyses",token),children()]);
  const plans=[],skipped={};
  for(const folder of roots.filter(x=>x.folder && x.name.startsWith("PREC_"))){
    const plan=planReportFolder(folder,await children(folder.id),roots,measurements,precision);
    if(plan.action==="rename")plans.push(plan);
    else skipped[plan.reason]=(skipped[plan.reason]||0)+1;
  }
  const stats={planned:plans.length,skipped,verified:0};
  if(apply && !log)throw Error("백업 기록이 필요합니다.");
  if(log)await log({type:"before",plans:plans.map(({id,row,folder,source,name})=>({id,name,
    measurement:{id:row.id,eTag:row.eTag,Source_File_ID:row.fields.Source_File_ID,Source_File_URL:row.fields.Source_File_URL},
    folder:{id:folder.id,name:folder.name,eTag:folder.eTag},file:{id:source.id,name:source.name,eTag:source.eTag,webUrl:source.webUrl,size:source.size}}))});
  if(!apply)return stats;
  const request=async(url,method,body,etag)=>{
    const headers=m.graphHeaders(token,{"Content-Type":"application/json",...(etag?{"If-Match":etag}:{})});
    const result=await m.fetchWithRetry(url,{method,headers,body:JSON.stringify(body)},{retryNetwork:false,retry5xx:false});
    return result.json();
  };
  if(!namesOnly){
    const cols=await m.graphGetAll(m.listUrl(site,"XRF_Measurements")+"/columns?$top=200",token);
    if(!["Source_File_ID","Source_File_URL"].every(name=>cols.some(c=>c.name===name))){
      throw Error("기존 파일 참조 열이 없습니다. 기본 이름 정리만 사용하세요.");
    }
  }
  if(namesOnly && plans.some(({row})=>row.fields.Source_File_ID || row.fields.Source_File_URL))throw Error("기존 파일 참조가 있어 이름만 변경할 수 없습니다.");
  for(const {id,row,folder,source,name} of plans){
    const rename=async(current,next)=>{
      if(!current.eTag)throw Error("버전 정보가 없습니다.");
      const changed=await request(itemUrl(current.id),"PATCH",{name:next},current.eTag);
      if(changed.id!==current.id || changed.name!==next)throw Error("이름 변경 검증 실패");
      return changed;
    };
    const current=await m.findListItem(site,"XRF_Measurements",row.id,token);
    if(current.eTag!==row.eTag)throw Error("측정정보가 변경되었습니다.");
    const files=await children(folder.id);
    if(files.length!==1 || files[0].id!==source.id || files[0].eTag!==source.eTag)throw Error("파일 구성이 변경되었습니다.");
    await log({type:"start",id});
    // Renaming the same folder/file retains the item IDs. Never delete or overwrite a document.
    await rename(folder,id);
    const updated=await children(folder.id);
    if(updated.length!==1 || updated[0].id!==source.id || updated[0].name!==source.name)throw Error("폴더 변경 후 검증 실패");
    await rename(updated[0],name);
    const linked=m.latestPrecisionFiles(await m.reportFiles(drive,id,token)).source;
    if(linked?.id!==source.id || linked.name!==name || !linked.webUrl || linked.size!==source.size)throw Error("원본 대조 실패");
    if(!namesOnly){
      await request(m.listUrl(site,"XRF_Measurements")+"/items/"+row.id+"/fields","PATCH",
        {Source_File_ID:source.id,Source_File_URL:linked.webUrl},row.eTag);
    }
    const saved=await m.findListItem(site,"XRF_Measurements",row.id,token);
    if(saved.fields.Title!==id || saved.fields.field_6!==name ||
       (namesOnly ? saved.eTag!==row.eTag : saved.fields.Source_File_ID!==source.id || saved.fields.Source_File_URL!==linked.webUrl)){
      throw Error("원본 링크 검증 실패");
    }
    await log({type:"verified",id});
    stats.verified++;
  }
  return stats;
}

if(process.argv[1] && import.meta.url===pathToFileURL(path.resolve(process.argv[1])).href){
  const apply=process.argv.includes("--apply");
  const dir=path.resolve(import.meta.dirname,"../db_test_backup");
  const file=path.join(dir,"xrf-file-rename-"+Date.now()+".jsonl");
  if(apply){await mkdir(dir,{recursive:true});await writeFile(file,"",{flag:"wx",mode:0o600});}
  try {
    const stats=await migrateReports({apply,namesOnly:!process.argv.includes("--link-existing-columns"),log:apply?entry=>appendFile(file,JSON.stringify(entry)+"\n"):undefined});
    console.log(JSON.stringify(stats));
  }catch(e){
    console.error("보고서 점검 중단",e.status||"",e.message.slice(0,110),apply?file:"");
    process.exitCode=1;
  }
}
