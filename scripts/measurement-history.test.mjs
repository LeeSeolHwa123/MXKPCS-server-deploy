// 측정 이력 탭: SharePoint 측정 기록에서 월별 이력을 만드는 규칙을 검증합니다.
import assert from "node:assert/strict";
import XLSX from "xlsx";
import {inspectTarget,revisionSheet} from "../lib/xrf-revision.js";
import {validateRevisionFile} from "../lib/xrf-input.js";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { createRequire } from "node:module";
import { transformWithOxc } from "vite";
import React from "react";
import { renderToStaticMarkup } from "react-dom/server";

const require=createRequire(import.meta.url);
const projectRoot=path.resolve(path.dirname(fileURLToPath(import.meta.url)),"..");
const sourcePath=path.join(projectRoot,"app.jsx");
const url=name=>pathToFileURL(require.resolve(name)).href;
let source=(await fs.readFile(sourcePath,"utf8")).replace('from "react"',`from "${url("react")}"`).replace('from "xlsx"',`from "${url("xlsx")}"`);
source=source.replace('from "./lib/xrf-identity.js"',`from "${pathToFileURL(path.join(projectRoot,"lib","xrf-identity.js")).href}"`);
// Static markup has no layout. Let AutoFitText defer its DOM measurements during SSR.
source=source.replace("useLayoutEffect, useCallback","useEffect as useLayoutEffect, useCallback");
source+=`\nexport {
  buildRuntimeFromSharePoint,deriveReplacementRelations,deriveRuntimeWorkflow,applyCurrentRiskPolicy,applyPeriodBasedCategories,
  buildMeasurementHistory,historyRowsByMeasurement,historySummary,historyChartBar,historyMonthOf,historyFilterValues,historyRowMatchesFilters,
  historyGapText,historyDate,excelSafeCell,itemAllPeriods,isRetiredHistoryItem,isDiscontinueRequestItem,
  sampleLabelListRows,workflowCaseForItem,isComplianceTarget,currentCompliancePeriod,openDuePeriodsInMonth,getCS,listNextDueValue,materialFilterValuesForItem,
  itemXrfDisplayPeriods,isPeriodOverdue,alignedMaterialScopes,canReceiveXrfMeasurement,
  analysisWorkflowSummary,xrfActionLabel,reportActionFor,reportRawRows,periodMeasurementsOf,parseUploadedXrfFile,revisionPartNumberMatches,revisionElementsComplete,revisionElementProblems,inspectUploadedReportIdentity,PeriodTable,ReportRevisionDialog
};`;
const transformed=await transformWithOxc(source,sourcePath,{lang:"jsx",jsx:{runtime:"automatic"}});
const code=transformed.code.replace('from "react/jsx-runtime"',`from "${url("react/jsx-runtime")}"`);
const app=await import(`data:text/javascript;base64,${Buffer.from(code).toString("base64")}#measurement-history`);

// A non-A1 used range and both Excel epochs must resolve to the physical O5 date.
for(const date1904 of [false,true]){
  const book=XLSX.utils.book_new();
  book.Workbook={WBProps:{date1904}};
  const sheet=XLSX.utils.aoa_to_sheet([]);
  XLSX.utils.sheet_add_aoa(sheet,[["Element","Pb","Hg","Cr","Cd","Cl","Br"],
    ["Content(ppm)",10,20,30,40,50,60],["Std.Deviation(ppm)",1,1,1,1,1,1],
    ["Judgment","OK","OK","OK","OK","OK","OK"]],{origin:"B8"});
  XLSX.utils.sheet_add_aoa(sheet,[[46314-(date1904?1462:0)]],{origin:"O5"});
  sheet.O5.z="yyyy-mm-dd";
  XLSX.utils.book_append_sheet(book,sheet,"Report");
  const bytes=XLSX.write(book,{type:"buffer",bookType:"xlsx"});
  const name="C-25.xlsx";
  const result=await app.parseUploadedXrfFile({name,arrayBuffer:async()=>bytes});
  assert.equal(result.measuredDate,"2026-10-19",result.error);
  validateRevisionFile(bytes,name,{partNumber:"C-25",sourceSheet:"Report",measuredDate:result.measuredDate,after:app.reportRawRows(result)});
}
for(const [sampleName,valid] of [["A - 01 (test)",true],["A-1",true],["A-02",false]]){
  const book=XLSX.utils.book_new();
  const sheet=XLSX.utils.aoa_to_sheet([
    ["Element","Pb","Hg","Cr","Cd","Cl","Br"],
    ["Content(ppm)",10,20,30,40,50,60],
    ["Std.Deviation(ppm)",1,1,1,1,1,1],
    ["Judgment","OK","OK","OK","OK","OK","OK"],
    [...Array(14).fill(""),"2025-11-15"],
    [],["Sample Name","",sampleName]
  ]);
  XLSX.utils.book_append_sheet(book,sheet,"Report");
  const bytes=XLSX.write(book,{type:"buffer",bookType:"xlsx"});
  const result=await app.parseUploadedXrfFile({name:"A-01.xlsx",arrayBuffer:async()=>bytes});
  assert.equal(result.parsed,true,result.error);
  assert.equal(result.reportPartNumbers.length,1);
  assert.equal(app.revisionPartNumberMatches(result,"A-01"),valid);
  assert.equal(app.inspectUploadedReportIdentity(result,{itemId:"ITEM_A01",code:"A-01"},[{itemId:"ITEM_A01",code:"A-01"}]).status,valid?"verified":"conflict");
}
{
  const result={elements:Object.fromEntries(["Pb","Hg","Cr","Cd","Cl","Br"].map(element=>[element,{rawPpm:"ND",rawSigma:"1",rawJudgement:"OK"}]))};
  assert.equal(app.revisionElementsComplete(result),true);
  for(const field of ["rawPpm","rawSigma","rawJudgement"]){
    const changed=structuredClone(result);
    changed.elements.Pb[field]=field==="rawJudgement"?"":"-";
    assert.equal(app.revisionElementsComplete(changed),false,field);
    assert.match(app.revisionElementProblems(changed).join(","),/Pb/);
  }
  assert.equal(app.inspectUploadedReportIdentity({fileName:"report.xlsx",reportIdentifiers:[]},{itemId:"ITEM_A01",code:"A-01"},[{itemId:"ITEM_A01",code:"A-01"}]).status,"unverified");
  assert.equal(app.inspectUploadedReportIdentity({fileName:"A-01.xlsx",reportIdentifiers:[]},{itemId:"ITEM_A01",code:"A-01"},[{itemId:"ITEM_A01",code:"A-01"},{itemId:"ITEM_OTHER",code:"A1"}]).status,"catalog-conflict");
}
const now=new Date();
const iso=(monthOffset,day)=>{const d=new Date(now.getFullYear(),now.getMonth()+monthOffset,day);return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,"0")}-${String(d.getDate()).padStart(2,"0")}`;};
const items=[],measurements=[],elements=[];
const addItem=(code,extra={})=>items.push({id:String(items.length+1),fields:{Title:`ITEM_${code}`,field_1:code,field_2:`품목 ${code}`,field_3:code,field_4:"Auxiliary Materials",field_5:"Assembly",field_6:"Others",field_8:"직접접촉+비잔류",field_9:"ExistingActive",field_10:true,...extra}});
const addMeasurement=(code,date,role,periodNo,{raw="ND",attemptNo=1,parent=null,suffix="01"}={})=>{
  const id=`${code}_${date.replaceAll("-","")}_${suffix}`;
  measurements.push({id:String(measurements.length+1),fields:{Title:id,field_1:`ITEM_${code}`,Measured_Date:`${date}T00:00:00Z`,field_3:role,field_4:attemptNo,field_5:parent,field_7:`Sheet1 [[MXKPCS:Period_No=${periodNo}]]`}});
  ["Pb","Hg","Cr","Cd","Cl","Br"].forEach(el=>elements.push({fields:{Title:id,field_1:el,field_2:el==="Pb"?raw:"ND",field_3:"",field_4:""}}));
  return id;
};
// 최초 측정만 있는 품목
addItem("A",{field_8:"비접촉"});
addMeasurement("A",iso(-6,10),"Initial",0,{raw:"100"});
const build=()=>{
  const runtime=app.buildRuntimeFromSharePoint({lists:{XRF_Items:items,XRF_Measurements:measurements,XRF_ElementResults:elements}});
  return app.applyPeriodBasedCategories(app.deriveReplacementRelations(runtime.items).map(app.applyCurrentRiskPolicy));
};
// P1 기한 내, P2 미측정, P3 지연, P4 기한 내 + 재측정. 월 1회 품목은 "NG(H) + 직접접촉" = 사용 불허 → 월 1회 정책을 이용합니다.
addItem("M1",{field_8:"직접접촉+잔류"});
addMeasurement("M1",iso(-6,10),"Initial",0,{raw:"900"});
addMeasurement("M1",iso(-5,8),"Periodic",1);
addMeasurement("M1",iso(-3,14),"Periodic",3);
const p4=addMeasurement("M1",iso(-2,9),"Periodic",4);
addMeasurement("M1",iso(-2,20),"Retest",4,{attemptNo:2,parent:p4});
// 단종 품목은 과거 실적과 마감일만 남깁니다.
addItem("D1",{field_8:"직접접촉+잔류",field_9:"Discontinued",Lifecycle_End_Date:`${iso(-3,20)}T00:00:00Z`});
addMeasurement("D1",iso(-6,10),"Initial",0,{raw:"900"});
addMeasurement("D1",iso(-5,9),"Periodic",1);

const all=build();
const rows=app.buildMeasurementHistory(all);
const of=code=>rows.filter(r=>r.code===code);
const pick=(code,pn)=>of(code).find(r=>r.pn===pn);
const cycle=code=>all.find(i=>i.code===code).cycle;
assert.equal(cycle("M1"),"Monthly");

{
  const item=all.find(candidate=>candidate.code==="M1");
  const original=item.__measurementMap[pick("M1","P1").measurementId];
  const render=date=>renderToStaticMarkup(React.createElement(app.ReportRevisionDialog,{
    target:{item,measurement:original,period:{num:1,due:iso(-5,10)},file:{name:"M1.xlsx"},
      result:{elements:original.elements,measuredDate:date,xrfResult:"OK"}},
    lang:"ko",onCancel:()=>{},onSave:()=>{}
  }));
  const originalError=console.error;
  console.error=(...args)=>{if(!String(args[0]||"").includes("useLayoutEffect does nothing on the server")) originalError(...args);};
  try{
    const blocked=render(iso(-1,15));
    assert.match(blocked,/최신 측정/);
    assert.doesNotMatch(blocked,/type="submit"/);
    assert.match(render(iso(-4,3)),/type="submit"/);
  }finally{console.error=originalError;}
}

assert.equal(pick("M1","R").status,"reference");
assert.equal(pick("M1","R").due,null,"최초 측정에는 마감일을 만들지 않는다");
assert.equal(pick("M1","P1").status,"ok");
assert.equal(pick("M1","P1").due,iso(-5,10));
assert.equal(pick("M1","P2").status,"overdue","이후 주기를 측정해도 빠진 주기는 이력에 남는다");
assert.equal(pick("M1","P3").status,"late");
assert.equal(pick("M1","P4").status,"ok","재측정일이 최초 측정의 이행 판정을 바꾸지 않는다");
assert.equal(pick("M1","P4").attempts.length,2);
assert.equal(pick("M1","P4").done,iso(-2,9));
assert.equal(app.historyGapText(pick("M1","P1")),"D-2");
assert.equal(app.historyGapText(pick("M1","P3")),"D+4");
assert.equal(app.historyGapText(pick("M1","P2")),"—");
for(const status of ["overdue","due_soon","upcoming","reference","nodue","retest","substituted"]){
  const row={status,due:iso(-1,10),done:["substituted","retest"].includes(status)?iso(-1,12):null};
  assert.equal(app.historyGapText(row),"—",status);
  assert.deepEqual(app.historyFilterValues([row],"hGap"),["—"]);
}

const currentMonth=iso(0,1).slice(0,7);
assert.ok(rows.every(r=>r.done||r.due.slice(0,7)<=currentMonth),"미래 달의 미측정 주기는 제외한다");

assert.equal(pick("D1","P1").status,"ok","단종 품목의 과거 Pn과 마감일을 복원한다");
assert.equal(pick("D1","P1").due,iso(-5,10));
assert.deepEqual(of("D1").map(r=>r.pn),["R","P1"],"단종 전 미측정도 마감 대상에서 제외한다");

const measured=app.historyRowsByMeasurement(rows);
assert.equal(measured.length,measurements.length,"측정월 기준은 저장된 측정을 빠짐없이 한 번씩 센다");
assert.equal(new Set(measured.map(r=>r.measurementId)).size,measurements.length);
assert.equal(measured.filter(r=>r.status==="retest").length,1);

const initialRows=rows.filter(r=>r.status==="reference");
assert.equal(app.historySummary(initialRows,"due").total,0,"최초 측정은 정기 마감 대상에서 제외한다");
for(const basis of ["due","done"]){
  assert.deepEqual(app.historyChartBar([],basis),{count:0,reference:0,regular:0,late:0,open:0});
  assert.deepEqual(app.historyChartBar(initialRows,basis),{count:3,reference:3,regular:0,late:0,open:0});
}
const mixed=[...initialRows,pick("M1","P1"),pick("M1","P2"),pick("M1","P3")];
assert.deepEqual(app.historyChartBar(mixed,"due"),{count:6,reference:3,regular:1,late:1,open:1});
assert.deepEqual(app.historyChartBar(app.historyRowsByMeasurement(mixed),"done"),{count:5,reference:3,regular:1,late:1,open:0});
assert.equal(app.historyChartBar(measured,"done").count,measurements.length,"최초 측정과 재측정을 중복 집계하지 않는다");

const p2Month=rows.filter(r=>r.code==="M1"&&app.historyMonthOf(r,"due")===iso(-4,1).slice(0,7));
const summary=app.historySummary(p2Month,"due");
assert.deepEqual([summary.total,summary.done,summary.open,summary.overdue],[1,0,1,1]);
for(const m of new Set(rows.map(r=>app.historyMonthOf(r,"due")))){
  const s=app.historySummary(rows.filter(r=>app.historyMonthOf(r,"due")===m),"due");
  assert.equal(s.done+s.open,s.total,`${m}: 완료 + 미측정 = 마감 대상`);
  assert.equal(s.ok+s.late,s.done,`${m}: 기한 내 + 지연 = 완료`);
}
// 헤더 필터: 값 정렬, 열 안에서는 OR, 열 사이는 AND
assert.deepEqual(app.historyFilterValues(of("M1"),"hPn").slice(0,3),["R","P1","P2"]);
const filtered=rows.filter(r=>app.historyRowMatchesFilters(r,{hCode:["M1"],hStatus:["ok","late"]}));
assert.deepEqual(filtered.map(r=>r.pn),["P1","P3","P4"]);
assert.equal(rows.filter(r=>app.historyRowMatchesFilters(r,{})).length,rows.length,"빈 필터는 전체를 보여 준다");
if(process.env.HISTORY_PAYLOAD) await fs.writeFile(process.env.HISTORY_PAYLOAD,JSON.stringify({ok:true,lists:{XRF_Items:items,XRF_Measurements:measurements,XRF_ElementResults:elements}}));

// 운영 API와 동일한 필드로 월말, 결측값, 재측정, 대체, 마감이 없는 경우를 검증합니다.
function fromPayload(payload){
  const db=app.buildRuntimeFromSharePoint(payload);
  const base=app.deriveReplacementRelations([...db.requestItems,...db.items]).map(app.applyCurrentRiskPolicy);
  return app.applyPeriodBasedCategories(base).map(item=>({...item,__workflow:app.deriveRuntimeWorkflow(item,db.precisionOverrides,{})}));
}
// Re-read corrected R and P1 from SharePoint. Old rows may have no period number.
for(const legacy of [false,true]){
  const copy=structuredClone(measurements);
  for(const [pn,date] of [["R",iso(-7,28)],["P1",iso(-4,3)]]){
    const h=copy.find(r=>r.fields.Title===pick("M1",pn).measurementId).fields;
    if(legacy) h.field_7="Old";
    h.field_7=revisionSheet(h,{measuredDate:date,sourceSheet:"Report"});
    h.Measured_Date=date+"T00:00:00Z";
  }
  const updated=fromPayload({lists:{XRF_Items:items,XRF_Measurements:copy,XRF_ElementResults:elements}});
  const actual=app.buildMeasurementHistory(updated).filter(r=>r.code==="M1");
  assert.equal(actual.find(r=>r.pn==="R").done,iso(-7,28));
  const p1=actual.find(r=>r.pn==="P1");
  assert.equal(p1.done,iso(-4,3));
  assert.equal(p1.status,"late");
  assert.equal(p1.measurementId,pick("M1","P1").measurementId);
  assert.equal(app.historyMonthOf(p1,"done"),iso(-4,3).slice(0,7));
  assert.deepEqual(actual.map(r=>[r.pn,r.due]),of("M1").map(r=>[r.pn,r.due]));
}
// SharePoint 재조회 때도 R에서 정한 주기가 유지되어야 합니다.
const cycleWith=(periodic,fields={})=>{
  const first=measurements.find(m=>m.fields.field_1==="ITEM_M1"&&m.fields.field_3==="Initial");
  const item={...items[1],fields:{...items[1].fields,...fields}};
  const later=periodic.map(([date,num],i)=>({fields:{Title:`LATER_${i}`,field_1:"ITEM_M1",
    Measured_Date:date,field_3:"Periodic",Period_No:num}}));
  const [result]=fromPayload({lists:{XRF_Items:[item],XRF_Measurements:[first,...later],XRF_ElementResults:elements}});
  return result.cycle;
};
assert.equal(cycleWith([]),"Monthly");
assert.equal(cycleWith([[iso(-1,10),1]]),"Monthly","최초 측정 5개월 뒤에 P1을 등록해도 월간 주기를 유지한다");
assert.equal(cycleWith([[iso(-1,10),1],[iso(0,10),2]],{Registered_Cycle:"Annual"}),"Annual");
assert.equal(cycleWith([[iso(-1,10),null]]),"Semiannual","이관된 반기 주기를 복원한다");
assert.equal(cycleWith([[iso(-1,10),null],[iso(0,10),2]]),"Semiannual","추가 측정 간격이 짧아도 반기 주기를 유지한다");
function fixture(records,extra={}){
  const XRF_Measurements=records.map(([date,role,period,id,parent],idx)=>({fields:{
    Title:id??`TEST_${idx}`,field_1:"ITEM_M1",Measured_Date:date,field_3:role,Period_No:period,field_5:parent,
  }}));
  const [item]=fromPayload({lists:{XRF_Items:[items[1]],XRF_Measurements}});
  return {...item,registeredCycle:"Monthly",...extra};
}
const history=item=>app.buildMeasurementHistory([item]);
const period=(list,pn)=>list.find(r=>r.pn===pn&&r.due);
const ref=["2024-01-31","Initial",0,"ref"];
// 실데이터와 동일한 변환 경로로 목록, 도래 차트와 라벨의 판정을 대조합니다.
{
  const master=(code,state,previous)=>({fields:{...items[1].fields,Title:"ITEM_"+code,field_1:code,
    field_9:state,field_10:state!=="ReplacedOld",Replacement_Of:previous,Registered_Cycle:"Monthly"}});
  const initial=row=>({fields:{Title:"R_"+row.fields.Title,field_1:row.fields.Title,
    Measured_Date:iso(-2,1),field_3:"Initial",Period_No:0}});
  const read=rows=>fromPayload({lists:{XRF_Items:rows,XRF_Measurements:rows.map(initial)}});
  const a=master("A","ReplacedOld"),b=master("B","ReplacedOld","A"),c=master("C","NewReplacement","B");
  const month=iso(1,1).slice(0,7);
  function expected(rows,codes){
    const active=app.alignedMaterialScopes(rows).operational;
    assert.deepEqual(rows.filter(i=>app.materialFilterValuesForItem(i,"dueMonth").includes(month)).map(i=>i.code),codes);
    assert.deepEqual(active.filter(i=>app.openDuePeriodsInMonth(i,month).length).map(i=>i.code),codes);
    assert.deepEqual(app.sampleLabelListRows(active,rows,[month]).map(i=>i.code),codes);
  }
  for(const order of [[c,b,a],[c,a,b],[a,b,c],[a,c,b],[b,c,a],[b,a,c]]) expected(read(order),["C"]);
  expected(read([a,b]),[]);
  const inactive=master("STOP","ExistingActive");
  inactive.fields.field_10=false;
  expected(read([inactive]),[]);
  const real=read([master("T-08","ExistingActive")]);
  expected(real,["T-08"]);
  assert.equal(app.workflowCaseForItem(real[0]),null);
  const good=master("GOOD","ExistingActive");
  const bad=master("BAD","ExistingActive");
  expected(read([bad,structuredClone(bad),good]),["GOOD"]);
  const collision=initial(bad);
  const lists={XRF_Items:[bad,good],XRF_Measurements:[initial(good),collision,{fields:{...collision.fields,field_3:"Periodic",Period_No:1}}]};
  const original=structuredClone(lists);
  const result=fromPayload({lists});
  expected(result,["GOOD"]);
  assert.equal(app.canReceiveXrfMeasurement(result[0]),false);
  assert.deepEqual(lists,original);
  // 하나의 측정 ID가 두 품목에 걸쳐 중복된 경우 양쪽 모두 연결하지 않습니다.
  const cross=structuredClone(lists);
  cross.XRF_Measurements[2].fields.field_1=good.fields.Title;
  expected(fromPayload({lists:cross}),[]);
  const reg=master("NEW","NewItem");
  const [unmeasured]=fromPayload({lists:{XRF_Items:[reg]}});
  assert(app.canReceiveXrfMeasurement(unmeasured),"최초 등록은 계속 허용");
  const [rejected]=read([inactive]);
  expected([{...rejected,approvalStatus:"반려",precisionRequired:true}],["STOP"]);
  for(const records of [
    [[iso(-1,1),"Periodic",1]],[[iso(-1,1),"Retest",null]],
    [["2026-02-30","Initial",0]],[[iso(1,1),"Initial",0]],
    [ref,["2024-02-02","Initial",0]]
  ]){
    const item=fixture(records);
    assert.equal(app.currentCompliancePeriod(item),null);
    assert.equal(app.isComplianceTarget(item),false);
    assert(!history(item).some(row=>row.due));
  }
  const recent=[iso(-2,1),"Initial",0];
  const far=fixture([recent,[iso(-1,2),"Periodic",30]]);
  assert.equal(app.currentCompliancePeriod(far).num,31);
  assert.equal(app.itemAllPeriods(far).filter(p=>p.num>30&&!p.measured).length,24);
  assert.equal(history(far).find(row=>row.pn==="P30").done,iso(-1,2));
  const substituted=fixture([recent],{periodEvents:[{periodNo:30,eventType:"SUBSTITUTED",effectiveDate:iso(-1,3)}]});
  assert.equal(app.currentCompliancePeriod(substituted).num,31);
  assert.equal(app.itemAllPeriods(substituted).filter(p=>p.num>30&&!p.measured).length,24);
  assert(app.itemAllPeriods(fixture([recent,[iso(-1,2),"Periodic",999999999]])).length<100);
}
const endMonth=fixture([ref,["2024-02-29","Periodic",1,"one"],["2024-03-01","Retest",1,"again","one"],["2024-04-01","Periodic",2]]);
const endRows=history(endMonth);
assert.equal(period(endRows,"P1").due,"2024-02-29");
assert.equal(app.historyGapText(period(endRows,"P1")),"D-DAY");
assert.equal(period(endRows,"P2").due,"2024-03-31");
assert.equal(app.historyGapText(period(endRows,"P2")),"D+1");
assert.equal(period(endRows,"P1").xrf,"확인 필요","원소 결과 누락을 OK로 표시하지 않는다");
assert.equal(app.historySummary(app.historyRowsByMeasurement(endRows),"done").retest,1);
assert.equal(app.historyRowsByMeasurement(endRows).find(r=>r.status==="retest").done,"2024-03-01");
assert.equal(period(history(fixture([ref],{registeredCycle:"Semiannual"})),"P1").due,"2024-07-31");
const annual=history(fixture([["2024-02-29","Initial",0],["2025-01-01","Periodic"],["2025-10-01","Periodic"]],{registeredCycle:"Annual"}));
assert.equal(period(annual,"P1").due,"2025-02-28");
assert.equal(period(annual,"P1").done,"2025-01-01");
assert.equal(period(annual,"P1").attempts.length,2);
assert.equal(app.historyRowsByMeasurement(annual).length,3);
const across=history(fixture([["2023-11-30","Initial",0],["2024-01-05","Periodic",1,"cross"],["2025-01-01","Retest",1,"retry","cross"]]));
assert.equal(app.historyMonthOf(period(across,"P1"),"due"),"2023-12");
assert.deepEqual(app.historyRowsByMeasurement(across).map(r=>app.historyMonthOf(r,"done")),["2023-11","2024-01","2025-01"]);
const noCycle=history({...endMonth,type:"Facility"});
assert.equal(app.historySummary(noCycle).total,0);
assert.equal(app.historyRowsByMeasurement(noCycle).length,4);
assert.equal(app.historySummary(noCycle).last,null);
assert.equal(app.historyRowsByMeasurement([...endRows,...endRows]).length,4);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1,"dupe"],["2024-02-28","Periodic",1,"dupe"]]))).length,2);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1,""]]))).length,1);
assert.equal(app.historyRowsByMeasurement(history(fixture([ref,["2024-02-28","Periodic",1],["2024-02-28","Periodic",1]]))).length,3);
const onDate=history(fixture([[iso(-1,1),"Initial",0]]));
assert.equal(period(onDate,"P1").status,now.getDate()===1?"due_soon":"overdue");
assert.equal(period(onDate,"P2"),undefined,"다음 달의 미측정 주기는 제외한다");
const today=iso(0,now.getDate());
const dueToday=history(fixture([[iso(-48,now.getDate()),"Initial",0]],{registeredCycle:"Annual"}));
assert.equal(period(dueToday,"P4").due,today);
assert.equal(period(dueToday,"P4").status,"due_soon");
assert.deepEqual(app.buildMeasurementHistory([null,{...endMonth,lifecycle:"Cancelled"},{...endMonth,_isRequestRecord:true}]),[]);
assert.deepEqual(app.buildMeasurementHistory(null),[]);
assert.deepEqual(history(fixture([])),[]);
for(const bad of ["2025-02-29","2024-04-31","2024-13-02","invalid","",null]){
  assert.equal(app.historyDate(bad),null);
  const invalidItem=fixture([ref,[bad,"Periodic",1]]);
  const invalid=history(invalidItem);
  assert.equal(app.itemAllPeriods(invalidItem)[1].measured,null);
  assert.equal(period(invalid,"P1").status,"overdue");
  assert.equal(app.historyRowsByMeasurement(invalid).length,1);
  assert.deepEqual(history(fixture([[bad,"Initial",0]])),[]);
}
assert.equal(app.historyDate("2024-02-29T00:00:00Z"),"2024-02-29");
const orphan=history(fixture([ref,["2024-02-27","Retest",1,"orphan","missing"]]));
assert.equal(period(orphan,"P1").status,"overdue");
assert.equal(app.historyRowsByMeasurement(orphan).find(r=>r.measurementId==="orphan").status,"retest");
const missingR=history(fixture([["2024-01-30","Periodic",2]]));
assert.deepEqual(missingR.map(r=>r.status),["nodue"]);
function checkRetired(item,rows){
  assert.ok(rows.filter(r=>r.item===item).every(r=>r.done),"종료 품목의 빈 회차는 이력에 표시하지 않는다");
  assert.equal(app.isComplianceTarget(item),false);
  assert.equal(app.canReceiveXrfMeasurement(item),false);
  assert.equal(app.getCS(item),"notAvailable");
  assert.equal(app.currentCompliancePeriod(item),null);
  assert.equal(app.listNextDueValue(item),"—");
  assert.deepEqual(app.materialFilterValuesForItem(item,"dueMonth"),[]);
  assert.deepEqual(app.openDuePeriodsInMonth(item,currentMonth),[]);
  assert.equal(app.isPeriodOverdue(item,{due:"2024-01-01",status:"overdue"}),false);
  assert.ok(app.itemXrfDisplayPeriods(item).every(p=>p.isReference||p.measured));
  assert.deepEqual(app.alignedMaterialScopes([item]).operational,[]);
}
for(const state of [{lifecycle:"ReplacedOld"},{lifecycle:"Discontinued"},{category:"changed"}]){
  for(const lifecycleEndDate of [null,"invalid","2024-12-31",today]){
    const item={...endMonth,...state,lifecycleEndDate,isCurrent:true};
    const closed=history(item);
    checkRetired(item,closed);
    assert.deepEqual(closed.map(r=>r.pn),["R","P1","P2"]);
    assert.equal(period(closed,"P2").status,"late");
    assert.equal(app.historyRowsByMeasurement(closed).length,4);
    assert.equal(app.itemXrfDisplayPeriods(item).find(p=>p.num===2)?.due,"2024-03-31");
  }
  const onlyRef=fixture([ref],{...state,lifecycleEndDate:today});
  assert.deepEqual(history(onlyRef).map(r=>r.pn),["R"]);
  const unmeasured=fixture([],{...state,lifecycleEndDate:today,__workflow:{stage:"XRF_REQUIRED"}});
  assert.deepEqual(history(unmeasured),[]);
  assert.equal(app.canReceiveXrfMeasurement(unmeasured),false);
  assert.equal(app.xrfActionLabel(unmeasured,"—"),"");
  const retest={...onlyRef,__workflow:{stage:"XRF_REMEASURE_REQUIRED"}};
  assert.equal(app.analysisWorkflowSummary([retest]).xrfRemeasure,0);
  assert.equal(app.xrfActionLabel(retest,"—"),"");
  const invalid=fixture([ref,["2024-02-31","Periodic",1]],{...state,lifecycleEndDate:today});
  checkRetired(invalid,history(invalid));
}
const successor={...endMonth,lifecycle:"NewReplacement",replacementOf:"OLD",isCurrent:true};
assert.equal(app.isComplianceTarget(successor),true);
assert.equal(app.canReceiveXrfMeasurement(successor),true);
assert.equal(app.canReceiveXrfMeasurement({lifecycle:"NewItem",type:"Facility"}),true);
assert.ok(app.currentCompliancePeriod(successor));
assert.ok(history(successor).some(r=>r.status==="overdue"));
const stopped=history({...endMonth,__workflow:{precision:{result:"NG",confirmedAt:"2024-04-30"}}});
assert.ok(stopped.every(r=>r.done||r.due<="2024-04-30"));
const monthly=all.find(i=>i.code==="M1");
const pastDue=app.itemAllPeriods(monthly).filter(p=>!p.measured&&p.due&&p.due<today);
assert.ok(pastDue.length>=2);
for(const p of pastDue){
  assert.equal(app.reportActionFor(monthly,p),"attach");
  assert.equal(app.reportActionFor({...monthly,lifecycle:"ReplacedOld"},p),"");
  assert.equal(app.reportActionFor({...monthly,lifecycle:"Discontinued"},p),"");
  assert.equal(app.reportActionFor(monthly,{...p,substitutionEvent:{}}),"");
  assert.equal(app.reportActionFor({...monthly,type:"Facility"},p),"");
}
const finalOK={role:"Periodic",elements:{Pb:{rawJudgement:"OK"}}};
const needsRetest={role:"Periodic",elements:{Pb:{rawJudgement:"??"}}};
assert.equal(app.reportActionFor(monthly,pastDue[0],[finalOK]),"");
assert.equal(app.reportActionFor(monthly,pastDue[0],[needsRetest]),"retest");
assert.equal(app.reportActionFor(monthly,pastDue[0],[{...needsRetest,role:"Retest",attemptNo:2}]),"");
assert.equal(app.reportActionFor({...monthly,registeredCycle:"Annual"},pastDue[0],[finalOK]),"additional");
assert.equal(app.reportActionFor(monthly,{num:0,isReference:true},[needsRetest]),"retest");
assert.equal(app.reportActionFor(monthly,{num:0,isReference:true},[finalOK]),"");

// Render the real cells, including multiple report attempts in the same period.
{
  const period={...pastDue[0],num:1,due:"2025-01-21",measurementId:null,measurementIds:[]};
  const report=(id,date,attached)=>({...finalOK,id,date,periodNo:1,...(attached?{sourceFileName:id+".xls",sourceFileUrl:"https://example.invalid/"+id}:{})});
  const one=report("TEST-A","2025-01-10",true),two=report("TEST-B","2025-01-11",false);
  const render=(history,props={},p=period)=>{
    const item={...monthly,history,latest:null,__measurementMap:Object.fromEntries(history.map(m=>[m.id,m]))};
    return renderToStaticMarkup(React.createElement(app.PeriodTable,{item,periods:[p],onUpload:()=>{},onRevise:()=>{},...props}));
  };
  const rows=html=>[...html.matchAll(/<tr[^>]*>(.*?)<\/tr>/gs)].slice(1)
    .map(m=>[...m[1].matchAll(/<td\b[^>]*>(.*?)<\/td>/gs)].map(cell=>cell[1]));
  const multiple=render([one,two]);
  assert.match(multiple,/XRF 보고서 첨부<\/th><th[^>]*>재첨부<\/th>/);
  const [first,second]=rows(multiple);
  assert.equal(first.length,7);
  assert.equal(second.length,2);
  assert.match(multiple,/rowSpan="2"/i);
  assert.match(first[5],/XRF 보고서 보기/);
  assert.doesNotMatch(first[5],/data-report-action/);
  assert.match(first[6],/data-report-action="replace".*TEST-A.*보고서 재첨부.*<svg/);
  assert.match(second[0],/data-report-action="upload".*TEST-B.*원본 첨부.*<svg/);
  assert.doesNotMatch(second[1],/button|input/);
  const [open]=rows(render([]));
  assert.match(open[5],/data-report-action="upload".*XRF 보고서 첨부.*<svg/);
  assert.doesNotMatch(open[6],/button|input/);
  assert.match(render([one],{lang:"en"}),/Attach XRF Report<\/th><th[^>]*>Replace<\/th>.*View XRF report.*Replace report/);
  assert.match(render([one],{busy:true}),/data-report-action="replace"[^>]*disabled/);
  assert.doesNotMatch(render([one,two],{onUpload:null,onRevise:null}),/type="file"/);
  assert.doesNotMatch(render([one],{item:{...monthly,history:[one],lifecycle:"Discontinued"}}),/type="file"/);
  const substitute=render([],{},{...period,substitutionEvent:{linkedMeasurement:one,substitutePartNumber:"T-901"}});
  assert.match(substitute,/XRF 보고서 보기.*T-901.*결과 보기/);
  assert.doesNotMatch(substitute,/type="file"/);
  const [retest]=rows(render([{...one,elements:needsRetest.elements}]));
  assert.match(retest[5],/재측정 첨부/);
  assert.match(retest[6],/보고서 재첨부/);
}
const event={periodNo:1,eventType:"SUBSTITUTED",status:"ACTIVE",effectiveDate:"2024-02-20"};
const original=fixture([ref],{periodEvents:[event]});
assert.equal(period(history(original),"P1").status,"substituted");
assert.equal(app.historyRowsByMeasurement(history(original)).length,1,"적용일만 있는 대체 처리는 실제 측정이 아니다");
const substitute=fixture([["2024-02-18","Initial",0,"sub"]],{code:"SUB"});
const linked={...original,periodEvents:[{...event,linkedMeasurement:substitute.latest,substitutePartNumber:"SUB"}]};
const retiredSubstitution=history({...linked,lifecycle:"Discontinued",lifecycleEndDate:today});
assert.deepEqual(retiredSubstitution.map(r=>r.status),["reference","substituted"]);
const combined=app.historyRowsByMeasurement(app.buildMeasurementHistory([linked,substitute]));
assert.equal(combined.length,2);
assert.equal(combined.find(r=>r.measurementId==="sub").code,"SUB");
assert.equal(app.excelSafeCell("=1+1"),"'=1+1");
assert.equal(app.excelSafeCell("  @test"),"'  @test");
assert.equal(app.excelSafeCell("a".repeat(33000)).length,32767);

// 선택한 로컬 API 응답 전체를 대조합니다. 원본 데이터와 품번은 출력하거나 저장하지 않습니다.
if(process.env.HISTORY_VERIFY_FILE){
  const backup=JSON.parse(await fs.readFile(process.env.HISTORY_VERIFY_FILE,"utf8"));
  const payload=backup.db?.lists?backup.db:backup;
  const raw=payload.lists.XRF_Measurements.map(r=>r.fields);
  const originals=Object.groupBy(payload.lists.XRF_ElementResults.map(r=>r.fields),f=>f.Title);
  const sourceItems=fromPayload(payload);
  const data=app.buildMeasurementHistory(sourceItems);
  const actual=app.historyRowsByMeasurement(data);
  const byId=new Map(raw.map(m=>[m.Title,m]));
  assert.equal(actual.length,raw.length);
  assert.equal(new Set(actual.map(r=>r.measurementId)).size,raw.length);
  for(const row of actual){
    const m=byId.get(row.measurementId);
    const displayed=app.reportRawRows(row.attempts[0]);
    const original=originals[row.measurementId]||[];
    assert.equal(original.length,6,"측정당 원소 수 불일치");
    for(const [i,code] of ["Pb","Hg","Cr","Cd","Cl","Br"].entries()){
      const matches=original.filter(f=>f.field_1===code);
      assert.equal(matches.length,1,"원소가 없거나 중복됨");
      const expected=["field_2","field_3","field_4"].map(key=>String(matches[0][key]??"").trim());
      assert.ok(displayed[i].every((v,j)=>v===expected[j]),"교체 화면의 비교값과 DB 원소 원본이 일치하지 않음");
    }
    assert.ok(m && row.item.itemId===m.field_1 && row.done===m.Measured_Date.slice(0,10),"원본 측정 ID·품목·날짜 대조 실패");
  }
  for(const [month,group] of Object.entries(Object.groupBy(data,r=>app.historyMonthOf(r,"due")))){
    const s=app.historySummary(group);
    const bar=app.historyChartBar(group,"due");
    assert.equal(bar.count,s.total+s.reference,month);
    assert.equal(bar.regular,s.ok,month);
    assert.equal(s.done+s.open,s.total,month);
    assert.equal(s.ok+s.late,s.done,month);
  }
  for(const [month,group] of Object.entries(Object.groupBy(actual,r=>app.historyMonthOf(r,"done")))){
    const bar=app.historyChartBar(group,"done");
    assert.equal(bar.count,group.length,month);
    assert.equal(bar.reference,raw.filter(m=>m.field_3==="Initial"&&m.Measured_Date.startsWith(month)).length,month);
  }
  let checkedPeriods=0;
  for(const item of sourceItems){
    if(app.isRetiredHistoryItem(item)) checkRetired(item,data);
    for (const p of app.itemXrfDisplayPeriods(item)) {
      const action=app.reportActionFor(item,p);
      if (p.substitutionEvent || app.isRetiredHistoryItem(item)) assert.equal(action,"");
      if (action==="attach") assert.ok(!p.measured && !p.isReference && !p.substitutionEvent);
    }
    if(app.isRetiredHistoryItem(item)||app.isDiscontinueRequestItem(item)||item.lifecycle==="Cancelled") continue;
    for(const p of app.itemAllPeriods(item)){
      if(!p.due||(!p.measured&&p.due.slice(0,7)>currentMonth)) continue;
      const matched=data.filter(row=>row.item===item && row.periodNo===p.num && row.due===p.due);
      assert.equal(matched.length,1,"기존 마감 주기별 이력은 한 건이어야 한다");
      assert.equal(matched[0].status,p.status==="compliant"?"ok":p.status);
      checkedPeriods++;
    }
  }
  const rowsByItem=Object.groupBy(payload.lists.XRF_Measurements,row=>row.fields.field_1);
  const itemsById=new Map(payload.lists.XRF_Items.map(row=>[row.fields.Title,row]));
  const manager={readList:async(_site,list)=>payload.lists[list]||[]};
  const baselineItems=new Map();
  const periodsOf=item=>app.itemAllPeriods(item).map(period=>({
    num:period.num,due:period.due,ids:[...(period.measurementIds||[])].sort()
  }));
  const blockedReasons=new Map();
  let dateSimulations=0,blockedSimulations=0;
  for(const record of payload.lists.XRF_Measurements){
    const header=record.fields;
    const itemRow=itemsById.get(header.field_1);
    const previousDate=String(header.Measured_Date||"").slice(0,10);
    const elementRows=originals[header.Title]||[];
    const before=["Pb","Hg","Cr","Cd","Cl","Br"].map(code=>{
      const element=elementRows.find(row=>row.field_1===code)||{};
      return ["field_2","field_3","field_4"].map(key=>String(element[key]??"").trim());
    });
    if(!itemRow || !previousDate) continue;
    for(const shift of [-1,1]){
      const date=new Date(previousDate+"T00:00:00Z");
      date.setUTCDate(date.getUTCDate()+shift);
      const measuredDate=date.toISOString().slice(0,10);
      const revision={measurementId:header.Title,itemId:header.field_1,partNumber:itemRow.fields.field_1,
        previousVersion:record.eTag,previousName:header.field_6||"",previousDate,measuredDate,
        sourceSheet:"Report",before,after:before};
      try{await inspectTarget(manager,"snapshot","unused",revision);}
      catch(error){
        assert.equal(error?.status,409,"예상하지 못한 날짜 정정 오류");
        const reason=String(error?.message||error);
        blockedReasons.set(reason,(blockedReasons.get(reason)||0)+1);
        blockedSimulations++;
        continue;
      }
      const related=rowsByItem[header.field_1];
      const ids=new Set(related.map(row=>row.fields.Title));
      const lists={...payload.lists,XRF_Items:[itemRow],XRF_Measurements:related,
        XRF_ElementResults:payload.lists.XRF_ElementResults.filter(row=>ids.has(row.fields.Title))};
      if(!baselineItems.has(header.field_1)){
        baselineItems.set(header.field_1,fromPayload({lists}).find(item=>item.itemId===header.field_1));
      }
      const initial=baselineItems.get(header.field_1);
      const modified={...lists,XRF_Measurements:related.map(row=>row===record?{
        ...row,fields:{...row.fields,Measured_Date:measuredDate,field_7:revisionSheet(row.fields,revision)}
      }:row)};
      const corrected=fromPayload({lists:modified}).find(item=>item.itemId===header.field_1);
      assert.deepEqual(periodsOf(corrected),periodsOf(initial),"날짜 정정 후 회차 또는 측정 연결 변경");
      assert.equal(corrected.__measurementMap[header.Title].date,measuredDate);
      if(initial.latestMeasurementId!==header.Title){
        assert.equal(corrected.latestMeasurementId,initial.latestMeasurementId,"과거 회차가 최신 측정으로 변경됨");
      }
      dateSimulations++;
    }
  }
  assert.equal(dateSimulations+blockedSimulations,payload.lists.XRF_Measurements.length*2);
  console.log(JSON.stringify({dateSimulations,blockedSimulations,blockedReasons:Object.fromEntries(blockedReasons)}));
  console.log(JSON.stringify({verified:actual.length,checkedPeriods,source:payload.generatedAt||payload.extractedAt}));
}
console.log(JSON.stringify({ok:true,fixtureRows:rows.length,fixtureMeasurements:measurements.length}));
