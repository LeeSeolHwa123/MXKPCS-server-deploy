const text=value=>String(value??"").trim();
const normalizedText=value=>text(value).normalize("NFKC").replace(/[‐-―−]/g,"-");
const normalizedLabel=value=>normalizedText(value).toLowerCase().replace(/[^a-z0-9가-힣]/g,"");
const partLabels=new Set(["partno","partnumber","품번"]);
const sampleLabels=new Set(["samplename","sampleid","시료명"]);

export function reportPartKey(value){
  const raw=normalizedText(value).toUpperCase();
  if(!raw) return "";
  const match=raw.match(/^([A-Z]{1,10})\s*[-_./]?\s*(\d+(?:(?:\s*[-_./]\s*|\s+)\d+)*)$/);
  if(!match) return `literal:${raw}`;
  const groups=match[2].split(/\s*[-_./]\s*|\s+/).map(group=>group.replace(/^0+(?=\d)/,""));
  return `part:${match[1]}:${groups.join(":")}`;
}

export function reportPartsMatch(first,second){
  const key=reportPartKey(first);
  return !!key && key===reportPartKey(second);
}

function identifiablePart(value){
  const raw=normalizedText(value);
  const suffix=raw.match(/(?:\(([^()]*)\)|\[([^\[\]]*)\])\s*$/);
  if(suffix && /(?:^|[^A-Z0-9])[A-Z]{1,10}\s*[-_./]?\s*\d/i.test(suffix[1]||suffix[2]||"")) return "";
  const match=raw.match(/^([A-Z]{1,10}\s*[-_./]?\s*\d+(?:(?:\s*[-_./]\s*|\s+)\d+)*)(?:\s*\([^()]*\)|\s*\[[^\[\]]*\])?$/i);
  return match?match[1].trim():"";
}

function identifier(label,value,explicit){
  const raw=text(value);
  if(!raw) return null;
  const candidate=identifiablePart(raw);
  return candidate||explicit||/^[A-Z]\s*[-_./]?\s*\d/i.test(normalizedText(raw))?{label:text(label),value:candidate||raw}:null;
}

export function reportIdentifiersFromGrid(grid){
  const found=[];
  for(const row of grid||[]){
    for(let index=0;index<row.length;index++){
      const cell=text(row[index]);
      const inline=cell.match(/^(.+?)\s*[:：]\s*(.+)$/);
      const label=inline?inline[1]:cell;
      const key=normalizedLabel(label);
      if(!partLabels.has(key) && !sampleLabels.has(key)) continue;
      const candidate=inline?inline[2]:row.slice(index+1,index+9).find(value=>text(value));
      const match=identifier(label,candidate,partLabels.has(key));
      if(match) found.push(match);
    }
  }
  return found;
}

export function reportIdentifiersFromJson(record){
  const data=record?.measurement||record?.item||record||{};
  const found=[];
  for(const [label,value] of Object.entries(data)){
    const key=normalizedLabel(label);
    if(!partLabels.has(key) && !sampleLabels.has(key)) continue;
    const match=identifier(label,value,partLabels.has(key));
    if(match) found.push(match);
  }
  return found;
}

export function reportIdentifiersFromFileName(fileName,partNumbers=[]){
  const stem=normalizedText(fileName).split(/[\\/]/).pop().replace(/\.[^.]+$/,"");
  const known=new Set(partNumbers.map(reportPartKey).filter(Boolean));
  const prefixes=new Set([...known].filter(key=>key.startsWith("part:")).map(key=>key.split(":")[1]));
  const found=new Map();
  const pattern=/(?<![A-Z0-9])([A-Z]{1,10}\s*[-_./]?\s*\d+(?:(?:\s*[-_./]\s*|\s+)\d+)*)(?![A-Z0-9])/gi;
  for(const match of stem.matchAll(pattern)){
    let value=match[1].trim();
    let key=reportPartKey(value);
    if(!known.has(key)){
      // A registered branch number takes precedence over a date-like suffix.
      const withoutDate=value.replace(/(?:\s*[-_.]\s*|\s+)(?:19|20)\d{2}(?:\d{4}|[-_. ]\d{1,2}[-_. ]\d{1,2})(?:[-_. ]\d{1,2})?$/,"").trim();
      if(withoutDate!==value){value=withoutDate;key=reportPartKey(value);}
    }
    // Keep unresolved numeric extensions of a known code visible to the conflict check.
    // Dropping them would let a conflicting report fall back to its internal identifier.
    const branch=key.split(":");
    let hasKnownParent=false;
    while(branch.length>3){
      branch.pop();
      if(known.has(branch.join(":"))){hasKnownParent=true;break;}
    }
    const exact=match[1].trim().toUpperCase()===stem.trim().toUpperCase();
    const prefix=key.startsWith("part:")?key.split(":")[1]:"";
    if(known.has(key) || hasKnownParent || (exact && prefixes.has(prefix))) found.set(key,{label:"파일명",value});
  }
  return [...found.values()];
}

export function assessReportIdentity(partNumber,identifiers=[],{fileName="",partNumbers=[]}={}){
  const expected=text(partNumber);
  const catalog=[expected,...partNumbers];
  const actual=(identifiers||[]).filter(entry=>text(entry?.value)).map(entry=>{
    // A description may include a model number. Accept it only when the entire
    // sample name is repeated in the filename, with no other catalog code.
    const raw=normalizedText(entry.value);
    const descriptor=raw.match(/^(.+?)\s*[(\[]([^\[\]()]+)[)\]]$/);
    if(!descriptor || !sampleLabels.has(normalizedLabel(entry.label)) ||
      normalizedText(fileName).replace(/\.[^.]+$/,"").toUpperCase()!==raw.toUpperCase() ||
      !reportPartsMatch(descriptor[1],expected) || identifiablePart(descriptor[2]) ||
      reportIdentifiersFromFileName(descriptor[2]+"_description.txt",catalog).length) return entry;
    return {...entry,value:descriptor[1].trim()};
  });
  if(!expected) return {status:"invalid-target",expected,actual};
  const file=reportIdentifiersFromFileName(fileName,catalog);
  if(file.length>1) return {status:"ambiguous-filename",expected,actual,file};
  if(file.length && !reportPartsMatch(file[0].value,expected)) return {status:"filename-mismatch",expected,actual,file};
  if(file.length && actual.some(entry=>!reportPartsMatch(entry.value,expected))) return {status:"conflict",expected,actual,file};
  if(file.length) return {status:"verified",source:"filename",expected,actual,file};
  if(!actual.length) return {status:"unverified",expected,actual};
  if(actual.some(entry=>!reportPartsMatch(entry.value,expected))) return {status:"mismatch",expected,actual};
  return {status:"verified",source:"report",expected,actual};
}

export function reportIdentityMessage(assessment,lang="ko"){
  const expected=assessment?.expected||"—";
  const found=(assessment?.actual||[]).map(entry=>`${entry.label}: ${entry.value}`).join(", ");
  const file=(assessment?.file||[]).map(entry=>entry.value).join(", ");
  if(assessment?.status==="catalog-conflict") return lang==="en"
    ? `More than one registered item matches ${expected}. Verify the part numbers before attaching the report.`
    : `정규화하면 ${expected}와 같은 품번이 여러 품목에 있습니다. 등록 품번을 확인한 뒤 다시 첨부하세요.`;
  if(assessment?.status==="ambiguous-filename") return lang==="en"
    ? `The file name contains multiple part numbers: ${file}. Selected: ${expected}. Choose or rename the correct file.`
    : `파일명에 서로 다른 품번이 있습니다: ${file}. 선택 품목: ${expected}. 파일을 확인하거나 이름을 정리하세요.`;
  if(assessment?.status==="filename-mismatch") return lang==="en"
    ? `Part number mismatch. Selected: ${expected}. File name: ${file}. Check the selected file.`
    : `품번 불일치. 선택 품목: ${expected}. 파일명에서 확인된 품번: ${file}. 첨부한 파일을 확인하세요.`;
  if(assessment?.status==="conflict") return lang==="en"
    ? `File name and report disagree. Selected: ${expected}. File name: ${file}. Report: ${found}. Check the original report.`
    : `파일명과 보고서 내부 품번이 다릅니다. 선택 품목: ${expected}. 파일명: ${file}. 보고서 내부: ${found}. 원본을 확인하세요.`;
  if(assessment?.status==="mismatch") return lang==="en"
    ? `Part number mismatch. Selected: ${expected}. Report: ${found}. Check the original report.`
    : `품번 불일치. 선택 품목: ${expected}. 보고서 내부: ${found}. 원본 보고서의 품번을 확인하세요.`;
  if(assessment?.status==="unverified") return lang==="en"
    ? `No part number was found in the file name or report. Check that the original belongs to ${expected} and confirm it explicitly.`
    : `파일명과 보고서 내부에서 품번을 찾지 못했습니다. 원본이 ${expected} 품목의 보고서인지 직접 확인해 주세요.`;
  return lang==="en"?"The selected part number is missing.":"선택한 품목의 품번을 확인할 수 없습니다.";
}